from __future__ import annotations

import io
import json
import os
import re
import shutil
import socket
import subprocess
import threading
import time
import uuid
import webbrowser
import base64
from datetime import datetime
from pathlib import Path
from urllib.parse import unquote, urlparse

from flask import Flask, jsonify, render_template_string, request, send_file, send_from_directory
from openpyxl import Workbook, load_workbook
from PIL import Image, ImageDraw, ImageFont, ImageGrab
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright

try:
    import win32con
    import win32gui
except ImportError:  # pragma: no cover - Windows runtime dependency
    win32con = None
    win32gui = None


APP_DIR = Path(__file__).parent.resolve()
CAPTURE_DIR = Path.home() / "Downloads" / "EvidenceCapture"
CAPTURE_DIR.mkdir(exist_ok=True)

CDP_URL = "http://localhost:9222"
DEFAULT_PORT = 18777

app = Flask(__name__)
jobs: dict[str, dict] = {}
_utck_proc = None


def now_text() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def safe_name(value: str, fallback: str = "capture") -> str:
    value = re.sub(r'[\\/:*?"<>|]+', "_", value or "")
    value = re.sub(r"\s+", " ", value).strip(" .")
    return (value[:90] or fallback)


def normalize_url(raw: str) -> str:
    url = (raw or "").strip()
    if url and not re.match(r"^https?://", url, re.I):
        url = "https://" + url
    return url


def auto_filename(url: str, idx: int) -> str:
    parsed = urlparse(url)
    host = parsed.netloc.replace("www.", "")
    path = unquote(parsed.path).strip("/").replace("/", "_")
    base = path or host or f"capture_{idx:03d}"
    return safe_name(base, f"capture_{idx:03d}")


def detect_site(url: str) -> str:
    host = (urlparse(url).netloc or "").lower()
    if "smartstore.naver.com" in host or "shopping.naver.com" in host:
        return "naver"
    if "coupang.com" in host:
        return "coupang"
    if "11st.co.kr" in host:
        return "11st"
    if "gmarket.co.kr" in host:
        return "gmarket"
    if "auction.co.kr" in host:
        return "auction"
    return host.replace("www.", "") or "general"


def is_semiauto(url: str) -> bool:
    return detect_site(url) in {"naver", "coupang"}


def log(job: dict, message: str, level: str = "info") -> None:
    job["log"].append({"time": now_text(), "message": message, "level": level})


def find_utck_exe() -> Path | None:
    candidates = [
        APP_DIR / "UTCk.exe",
        APP_DIR / "UTCK.exe",
        Path.home() / "Downloads" / "UTCk.exe",
        Path.home() / "Downloads" / "UTCK.exe",
    ]
    return next((p for p in candidates if p.exists()), None)


def window_area(hwnd: int) -> int:
    if not win32gui:
        return 0
    try:
        left, top, right, bottom = win32gui.GetWindowRect(hwnd)
        return max(0, right - left) * max(0, bottom - top)
    except Exception:
        return 0


def find_window(title_part: str) -> int | None:
    if not win32gui:
        return None
    found: list[tuple[int, int]] = []

    def enum(hwnd, _):
        if not win32gui.IsWindowVisible(hwnd):
            return
        title = win32gui.GetWindowText(hwnd) or ""
        if title_part.lower() not in title.lower():
            return
        try:
            found.append((window_area(hwnd), hwnd))
        except Exception:
            pass

    win32gui.EnumWindows(enum, None)
    if not found:
        return None
    return sorted(found, reverse=True)[0][1]


def find_chrome_window() -> int | None:
    return find_window("Chrome")


def find_chrome_window_for_page(page) -> int | None:
    if not win32gui:
        return None
    try:
        page_title = page.title() or ""
    except Exception:
        page_title = ""
    matches: list[tuple[int, int]] = []

    def enum(hwnd, _):
        if not win32gui.IsWindowVisible(hwnd):
            return
        title = win32gui.GetWindowText(hwnd) or ""
        if "chrome" not in title.lower():
            return
        area = window_area(hwnd)
        if area < 80_000:
            return
        score = area
        if page_title and page_title in title:
            score += 100_000_000
        try:
            if hwnd == win32gui.GetForegroundWindow():
                score += 50_000_000
        except Exception:
            pass
        matches.append((score, hwnd))

    try:
        win32gui.EnumWindows(enum, None)
    except Exception:
        return None
    if not matches:
        return None
    return sorted(matches, reverse=True)[0][1]


def active_chrome_window() -> int | None:
    if not win32gui:
        return None
    try:
        hwnd = win32gui.GetForegroundWindow()
        title = win32gui.GetWindowText(hwnd) or ""
        if win32gui.IsWindowVisible(hwnd) and "chrome" in title.lower() and window_area(hwnd) > 80_000:
            return hwnd
    except Exception:
        return None
    return None


def find_chrome_window_by_keywords(keywords: list[str], min_area: int = 80_000) -> int | None:
    if not win32gui:
        return None
    scored: list[tuple[int, int]] = []
    lowered = [kw.lower() for kw in keywords]

    def enum(hwnd, _):
        if not win32gui.IsWindowVisible(hwnd):
            return
        title = win32gui.GetWindowText(hwnd) or ""
        lower_title = title.lower()
        if "chrome" not in lower_title:
            return
        area = window_area(hwnd)
        if area < min_area:
            return
        score = area
        for idx, kw in enumerate(lowered):
            if kw and kw in lower_title:
                score += 100_000_000 - idx
        try:
            if hwnd == win32gui.GetForegroundWindow():
                score += 50_000_000
        except Exception:
            pass
        if score > area:
            scored.append((score, hwnd))

    try:
        win32gui.EnumWindows(enum, None)
    except Exception:
        return None
    if not scored:
        return None
    return sorted(scored, reverse=True)[0][1]


def find_utck_window() -> int | None:
    hwnd = find_window("UTCk")
    return hwnd or find_window("UTCK")


def launch_or_find_utck() -> bool:
    global _utck_proc
    if find_utck_window():
        return True
    exe = find_utck_exe()
    if not exe:
        return False
    try:
        _utck_proc = subprocess.Popen([str(exe)], cwd=str(exe.parent))
        time.sleep(1.2)
        return find_utck_window() is not None
    except Exception:
        return False


def activate_window(hwnd: int | None) -> None:
    if not hwnd or not win32gui:
        return
    try:
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        win32gui.SetForegroundWindow(hwnd)
    except Exception:
        pass


def chrome_rect(hwnd: int | None = None) -> tuple[int, int, int, int] | None:
    hwnd = hwnd or find_chrome_window()
    if not hwnd or not win32gui:
        return None
    try:
        rect = win32gui.GetWindowRect(hwnd)
        if rect[2] - rect[0] < 500 or rect[3] - rect[1] < 400:
            return None
        return rect
    except Exception:
        return None


def place_utck_on_chrome(hwnd: int | None = None) -> None:
    if not win32gui:
        return
    chrome = chrome_rect(hwnd)
    utck = find_utck_window()
    if not chrome or not utck:
        return
    try:
        left, top, right, bottom = chrome
        u_left, u_top, u_right, u_bottom = win32gui.GetWindowRect(utck)
        width = u_right - u_left
        height = u_bottom - u_top
        x = left + max(30, (right - left - width) // 2)
        y = bottom - height - 180
        win32gui.ShowWindow(utck, win32con.SW_RESTORE)
        win32gui.SetWindowPos(
            utck,
            win32con.HWND_TOPMOST,
            x,
            y,
            width,
            height,
            win32con.SWP_SHOWWINDOW,
        )
    except Exception:
        pass


def resize_chrome_to_portrait(page) -> bool:
    if not win32gui:
        return False
    hwnd = find_chrome_window_for_page(page) or active_chrome_window() or find_chrome_window()
    if not hwnd:
        return False
    try:
        screen_w = win32gui.GetSystemMetrics(0)
        screen_h = win32gui.GetSystemMetrics(1)
        target_w = min(max(1360, screen_w - 120), 1680)
        target_h = min(max(820, int(target_w * 0.62)), screen_h - 80)
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        win32gui.SetWindowPos(
            hwnd,
            win32con.HWND_NOTOPMOST,
            0,
            0,
            target_w,
            target_h,
            win32con.SWP_SHOWWINDOW,
        )
        try:
            page.set_viewport_size({"width": max(900, target_w - 24), "height": max(640, target_h - 120)})
        except Exception:
            pass
        time.sleep(0.4)
        return True
    except Exception:
        return False


def close_page_overlays(page) -> None:
    try:
        page.bring_to_front()
    except Exception:
        pass
    for _ in range(2):
        try:
            page.keyboard.press("Escape")
            page.wait_for_timeout(350)
        except Exception:
            break


def is_black_capture(img: Image.Image) -> bool:
    if img.width < 200 or img.height < 150:
        return True
    sample = img.convert("L").resize((240, max(1, int(240 * img.height / img.width))))
    pixels = list(sample.getdata())
    visible_ratio = sum(1 for value in pixels if value > 30) / max(1, len(pixels))
    return visible_ratio < 0.02


def trim_dark_window_edges(img: Image.Image, max_trim: int = 32) -> Image.Image:
    gray = img.convert("L")
    left, top, right, bottom = 0, 0, img.width, img.height

    def col_mean(x: int) -> float:
        return sum(gray.getpixel((x, y)) for y in range(0, gray.height, max(1, gray.height // 200))) / min(200, gray.height)

    def row_mean(y: int) -> float:
        return sum(gray.getpixel((x, y)) for x in range(0, gray.width, max(1, gray.width // 200))) / min(200, gray.width)

    for _ in range(max_trim):
        if left < right - 100 and col_mean(left) < 12:
            left += 1
        if right > left + 100 and col_mean(right - 1) < 12:
            right -= 1
        if top < bottom - 100 and row_mean(top) < 12:
            top += 1
        if bottom > top + 100 and row_mean(bottom - 1) < 12:
            bottom -= 1
    if (left, top, right, bottom) == (0, 0, img.width, img.height):
        return img
    return img.crop((left, top, right, bottom))


def grab_window_rect(rect: tuple[int, int, int, int]) -> Image.Image | None:
    left, top, right, bottom = rect
    width = right - left
    height = bottom - top
    if width < 200 or height < 150:
        return None
    try:
        import mss

        with mss.mss() as sct:
            shot = sct.grab({"left": left, "top": top, "width": width, "height": height})
            return Image.frombytes("RGB", shot.size, shot.bgra, "raw", "BGRX")
    except Exception:
        pass
    try:
        return ImageGrab.grab(bbox=rect, include_layered_windows=True, all_screens=True)
    except TypeError:
        try:
            return ImageGrab.grab(bbox=rect)
        except Exception:
            return None
    except Exception:
        return None


def generated_clock_overlay(max_width: int, max_height: int) -> Image.Image | None:
    max_width = int(max_width or 0)
    max_height = int(max_height or 0)
    if max_width < 160 or max_height < 52:
        return None

    width = min(max_width, 480)
    height = min(max_height, 112)
    img = Image.new("RGB", (width, height), (0, 0, 0))
    draw = ImageDraw.Draw(img)
    now = datetime.now()
    weekday = ["월", "화", "수", "목", "금", "토", "일"][now.weekday()]
    line1 = "대한민국"
    line2 = now.strftime(f"%Y/%m/%d {weekday}요일 %H:%M:%S")

    size1 = max(18, min(34, height // 3))
    size2 = max(14, min(30, height // 3))
    font1 = font(size1, bold=True)
    font2 = font(size2, bold=True)
    while draw.textlength(line2, font=font2) > width - 24 and size2 > 10:
        size2 -= 1
        font2 = font(size2, bold=True)

    green = (0, 255, 64)
    total_h = size1 + size2 + 12
    y = max(8, (height - total_h) // 2)
    x1 = max(10, int((width - draw.textlength(line1, font=font1)) // 2))
    x2 = max(10, int((width - draw.textlength(line2, font=font2)) // 2))
    draw.text((x1, y), line1, fill=green, font=font1)
    draw.text((x2, y + size1 + 10), line2, fill=green, font=font2)
    return img


def capture_utck_overlay(max_width: int, max_height: int) -> Image.Image | None:
    if not win32gui:
        return generated_clock_overlay(max_width, max_height)
    hwnd = find_utck_window()
    if not hwnd:
        return generated_clock_overlay(max_width, max_height)
    try:
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        win32gui.SetWindowPos(
            hwnd,
            win32con.HWND_TOPMOST,
            0,
            0,
            0,
            0,
            win32con.SWP_NOMOVE | win32con.SWP_NOSIZE | win32con.SWP_SHOWWINDOW,
        )
        time.sleep(0.12)
        img = grab_window_rect(win32gui.GetWindowRect(hwnd))
        if img is None or is_black_capture(img):
            return generated_clock_overlay(max_width, max_height)
        img = trim_dark_window_edges(img)
        scale = min(1.0, max_width / img.width, max_height / img.height)
        if scale < 1.0:
            img = img.resize((max(1, int(img.width * scale)), max(1, int(img.height * scale))), Image.Resampling.LANCZOS)
        return img
    except Exception:
        return generated_clock_overlay(max_width, max_height)


def capture_chrome_screen(out_path: Path, page=None, prefer_active: bool = True, with_clock: bool = True) -> bool:
    hwnd = find_chrome_window_for_page(page) if page is not None else None
    hwnd = hwnd or (active_chrome_window() if prefer_active else None)
    hwnd = hwnd or find_chrome_window()
    rect = chrome_rect(hwnd)
    if not rect:
        return False
    activate_window(hwnd)
    if with_clock:
        place_utck_on_chrome(hwnd)
    time.sleep(0.35)
    img = grab_window_rect(rect)
    if img is None:
        return False
    if is_black_capture(img):
        return False
    img = trim_dark_window_edges(img)
    img.save(out_path)
    return True


def capture_window_image(hwnd: int | None, out_path: Path, with_clock: bool = True) -> bool:
    if not hwnd or not win32gui:
        return False
    try:
        activate_window(hwnd)
        time.sleep(0.25)
        img = grab_window_rect(win32gui.GetWindowRect(hwnd))
        if img is None or is_black_capture(img):
            return False
        img = trim_dark_window_edges(img)
        if with_clock:
            clock = capture_utck_overlay(max_width=int(img.width * 0.38), max_height=int(img.height * 0.18))
            if clock:
                img.paste(clock, (img.width - clock.width - 14, img.height - clock.height - 14))
        img.save(out_path)
        return True
    except Exception:
        return False


def capture_seller_popup_window(out_path: Path, with_clock: bool = True) -> bool:
    keywords = ["판매자 정보", "판매자정보", "판매자", "seller", "seller-info"]
    hwnd = None
    if win32gui:
        try:
            active = win32gui.GetForegroundWindow()
            title = (win32gui.GetWindowText(active) or "").lower()
            if "chrome" in title and any(keyword.lower() in title for keyword in keywords):
                hwnd = active
        except Exception:
            hwnd = None
    hwnd = hwnd or find_chrome_window_by_keywords(keywords)
    return capture_window_image(hwnd, out_path, with_clock=with_clock)


def capture_browser_view(page, out_path: Path, with_clock: bool = True) -> bool:
    try:
        page.bring_to_front()
    except Exception:
        pass
    try:
        tmp_path = out_path.with_suffix(out_path.suffix + ".tmp.png")
        page.screenshot(path=str(tmp_path), full_page=False)
        body = Image.open(tmp_path).convert("RGB")
        if is_black_capture(body):
            return False
        bar_h = 64
        bar = Image.new("RGB", (body.width, bar_h), (242, 242, 242))
        draw = ImageDraw.Draw(bar)
        url_font = font(20)
        field_left = 16
        field_right = body.width - 16
        field_top = 12
        field_bottom = bar_h - 12
        try:
            draw.rounded_rectangle(
                (field_left, field_top, field_right, field_bottom),
                radius=18,
                fill=(255, 255, 255),
                outline=(214, 219, 225),
                width=1,
            )
        except Exception:
            draw.rectangle((field_left, field_top, field_right, field_bottom), fill=(255, 255, 255), outline=(214, 219, 225))
        draw.ellipse((field_left + 14, bar_h // 2 - 7, field_left + 28, bar_h // 2 + 7), outline=(90, 96, 105), width=2)
        url_text = unquote(page.url)
        max_url_width = max(80, field_right - field_left - 58)
        while draw.textlength(url_text, font=url_font) > max_url_width and len(url_text) > 16:
            url_text = url_text[:-8] + "..."
        draw.text((field_left + 42, bar_h // 2 - 13), url_text, fill=(30, 34, 40), font=url_font)
        out = Image.new("RGB", (body.width, body.height + bar_h), "white")
        out.paste(bar, (0, 0))
        out.paste(body, (0, bar_h))
        if with_clock:
            clock = capture_utck_overlay(max_width=int(out.width * 0.34), max_height=int(out.height * 0.18))
            if clock:
                out.paste(clock, (out.width - clock.width - 18, out.height - clock.height - 18))
        out.save(out_path)
        try:
            tmp_path.unlink()
        except Exception:
            pass
        return True
    except Exception:
        return False


def capture_view(page, out_path: Path, prefer_active: bool = True, with_clock: bool = True) -> bool:
    if capture_browser_view(page, out_path, with_clock=with_clock):
        return True
    return capture_chrome_screen(out_path, page=page, prefer_active=prefer_active, with_clock=with_clock)


def font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    names = ["malgunbd.ttf" if bold else "malgun.ttf", "arial.ttf"]
    for name in names:
        path = Path("C:/Windows/Fonts") / name
        if path.exists():
            return ImageFont.truetype(str(path), size)
    return ImageFont.load_default()


def draw_wrapped(draw: ImageDraw.ImageDraw, text: str, xy: tuple[int, int], fnt, fill, max_width: int, line_gap: int = 8) -> int:
    x, y = xy
    words = list(text)
    line = ""
    for ch in words:
        test = line + ch
        if draw.textlength(test, font=fnt) <= max_width:
            line = test
        else:
            draw.text((x, y), line, font=fnt, fill=fill)
            y += fnt.size + line_gap
            line = ch
    if line:
        draw.text((x, y), line, font=fnt, fill=fill)
        y += fnt.size + line_gap
    return y


def make_pdf_page(
    title: str,
    image_path: Path | None,
    url: str,
    captured_at: str,
    page_no: int,
    total_pages: int,
    output_kind: str,
) -> Image.Image:
    width, height = 1754, 1240  # A4 landscape at about 150 DPI.
    margin = 16
    page = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(page)

    if image_path and image_path.exists():
        img = Image.open(image_path).convert("RGB")
        max_w = width - margin * 2
        max_h = height - margin * 2
        scale = min(max_w / img.width, max_h / img.height)
        new_size = (max(1, int(img.width * scale)), max(1, int(img.height * scale)))
        img = img.resize(new_size, Image.Resampling.LANCZOS)
        x = (width - img.width) // 2
        y = (height - img.height) // 2
        page.paste(img, (x, y))
    else:
        draw.text((margin, margin), "capture image missing", font=font(24), fill=(160, 50, 50))
    return page


def build_integrated_pdf(folder: Path, base: str, url: str, site: str, captures: list[dict]) -> Path:
    captured_at = now_text()
    total_pages = max(1, len(captures))
    pages = []
    for idx, item in enumerate(captures, start=1):
        pages.append(
            make_pdf_page(
                title=item["title"],
                image_path=Path(item["path"]),
                url=url,
                captured_at=item.get("captured_at", captured_at),
                page_no=idx,
                total_pages=total_pages,
                output_kind=item["kind"],
            )
        )
    if not pages:
        pages = [make_pdf_page("capture", None, url, captured_at, 1, 1, "capture")]
    pdf_path = folder / f"{base}_증거자료_통합.pdf"
    pages[0].save(pdf_path, "PDF", resolution=150.0, save_all=True, append_images=pages[1:])
    return pdf_path


def save_chrome_print_pdf(page, folder: Path, base: str, job: dict) -> Path | None:
    pdf_path = folder / f"{base}_크롬페이지인쇄.pdf"
    header = """
        <div style="font-family:Arial,'Malgun Gothic',sans-serif;font-size:8px;color:#555;width:100%;padding:0 8mm;">
            <span class="title"></span>
        </div>
    """
    footer = """
        <div style="font-family:Arial,'Malgun Gothic',sans-serif;font-size:8px;color:#555;width:100%;padding:0 8mm;">
            <span class="url"></span>
            <span style="float:right;"><span class="pageNumber"></span>/<span class="totalPages"></span></span>
        </div>
    """
    try:
        close_blocking_modals(page)
        try:
            page.emulate_media(media="screen")
        except Exception:
            pass
        page.pdf(
            path=str(pdf_path),
            format="A4",
            landscape=True,
            print_background=True,
            display_header_footer=True,
            header_template=header,
            footer_template=footer,
            margin={"top": "12mm", "bottom": "14mm", "left": "8mm", "right": "8mm"},
            prefer_css_page_size=False,
        )
        return pdf_path if pdf_path.exists() else None
    except Exception as first_error:
        try:
            client = page.context.new_cdp_session(page)
            result = client.send(
                "Page.printToPDF",
                {
                    "landscape": True,
                    "printBackground": True,
                    "displayHeaderFooter": True,
                    "headerTemplate": header,
                    "footerTemplate": footer,
                    "paperWidth": 11.69,
                    "paperHeight": 8.27,
                    "marginTop": 0.47,
                    "marginBottom": 0.55,
                    "marginLeft": 0.31,
                    "marginRight": 0.31,
                    "preferCSSPageSize": False,
                },
            )
            pdf_path.write_bytes(base64.b64decode(result["data"]))
            return pdf_path if pdf_path.exists() else None
        except Exception as second_error:
            log(job, f"크롬 페이지 인쇄 PDF 저장 실패: {str(second_error or first_error)[:160]}", "warn")
            return None


def parse_excel_file(file_obj) -> list[dict]:
    wb = load_workbook(file_obj, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    header = [str(v or "").strip().lower() for v in rows[0]]
    filename_idx = None
    url_idx = None
    for i, h in enumerate(header):
        if h in {"filename", "file", "name", "파일명", "관리명"}:
            filename_idx = i
        if h in {"url", "주소", "링크"}:
            url_idx = i
    if url_idx is None:
        url_idx = 1 if len(header) > 1 else 0
    if filename_idx is None and url_idx != 0:
        filename_idx = 0

    parsed = []
    for idx, row in enumerate(rows[1:], start=1):
        raw_url = row[url_idx] if url_idx < len(row) else None
        url = normalize_url(str(raw_url or ""))
        if not url:
            continue
        filename = ""
        if filename_idx is not None and filename_idx < len(row):
            filename = safe_name(str(row[filename_idx] or ""))
        parsed.append({"filename": filename, "url": url, "idx": idx})
    return parsed


def create_template_bytes() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "URL목록"
    ws.append(["filename", "URL"])
    ws.append(["001_상품명", "https://smartstore.naver.com/example/products/123"])
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def wait_for_manual(job: dict, prompt: str, url: str) -> str:
    job["manual"] = {"pending": True, "prompt": prompt, "url": url}
    log(job, prompt, "wait")
    while not job.get("cancel"):
        action = job.pop("manual_action", None)
        if action in {"continue", "skip"}:
            job["manual"] = None
            return action
        time.sleep(0.4)
    job["manual"] = None
    return "skip"


def try_click_text(page, texts: list[str]) -> bool:
    for text in texts:
        try:
            locator = page.get_by_text(text, exact=False)
            count = locator.count()
            if count:
                locator.nth(0).click(timeout=2500)
                page.wait_for_timeout(700)
                return True
        except Exception:
            continue
    return False


def try_open_seller_detail(page, context):
    before = len(context.pages)
    clicked = try_click_text(page, ["상세정보 확인하기", "판매자 상세정보", "판매자 상세정보 확인", "사업자 상세정보", "사업자 정보 확인"])
    if not clicked:
        return page
    try:
        page.wait_for_timeout(1200)
    except Exception:
        pass
    if len(context.pages) > before:
        detail_page = context.pages[-1]
        try:
            detail_page.wait_for_load_state("domcontentloaded", timeout=8000)
            detail_page.bring_to_front()
        except Exception:
            pass
        return detail_page
    return page


def expand_detail(page) -> None:
    def scroll_to_mount() -> None:
        try:
            page.evaluate(r"""
                async () => {
                    await new Promise((resolve) => {
                        let y = 0;
                        const step = Math.max(500, Math.floor(window.innerHeight * 0.65));
                        const timer = setInterval(() => {
                            const maxY = Math.max(
                                document.body.scrollHeight,
                                document.documentElement.scrollHeight
                            ) - window.innerHeight;
                            window.scrollTo(0, y);
                            y += step;
                            if (y > maxY + step) {
                                clearInterval(timer);
                                resolve();
                            }
                        }, 120);
                    });
                }
            """)
        except Exception:
            pass

    def click_expand_candidates() -> int:
        try:
            return int(page.evaluate(r"""
                () => {
                    const exactIncludes = [
                        '상세정보 펼쳐보기',
                        '상세정보 더보기',
                        '상세정보 펼치기',
                        '상품정보 펼쳐보기',
                        '상품정보 더보기',
                        '상품설명 더보기',
                        '상품상세 더보기',
                        '상품상세 펼쳐보기',
                        '상세설명 더보기',
                        '상세설명 펼쳐보기',
                        '필수 표기 정보 더보기',
                        '필수정보 더보기',
                        '상품판매/고시정보 보기',
                        '상품판매 고시정보 보기',
                    ];
                    const genericIncludes = ['더보기', '펼쳐보기', '전체보기', '열기'];
                    const productContexts = [
                        '상세정보',
                        '상품정보',
                        '상품 상세',
                        '상품상세',
                        '상세설명',
                        '상품설명',
                        '필수 표기',
                        '필수정보',
                        '상품판매/고시',
                        '상품판매 고시',
                        '상품 정보 제공 고시',
                        '인증정보',
                    ];
                    const excludeContexts = [
                        '리뷰',
                        '상품평',
                        'Q&A',
                        '문의',
                        '판매자정보',
                        '판매자 정보',
                        '판매자',
                        '반품',
                        '교환',
                        '추천',
                        '연관상품',
                        '옵션',
                        '쿠폰',
                        '혜택',
                        '배송정보',
                        '배송 정보',
                        '장바구니',
                        '구매하기',
                        '로그인',
                        '회원가입',
                        '검색',
                        '알림',
                        '신고',
                        '상품 신고',
                        '상품정보 신고',
                    ];
                    const closeWords = ['접기', '닫기', '닫힘'];
                    const selectors = [
                        'button',
                        'a',
                        'summary',
                        '[role="button"]',
                        '[aria-expanded]',
                        '[class*="button" i]',
                        '[class*="more" i]',
                        '[class*="expand" i]',
                    ];
                    const candidates = Array.from(document.querySelectorAll(selectors.join(',')));
                    const seen = new WeakSet();
                    let clicked = 0;

                    function visible(el) {
                        const cs = getComputedStyle(el);
                        const r = el.getBoundingClientRect();
                        return cs.display !== 'none'
                            && cs.visibility !== 'hidden'
                            && r.width > 2
                            && r.height > 2;
                    }

                    function textOf(el) {
                        return [
                            el.innerText || '',
                            el.textContent || '',
                            el.getAttribute('aria-label') || '',
                            el.getAttribute('title') || '',
                            el.getAttribute('alt') || '',
                        ].join(' ').replace(/\s+/g, ' ').trim();
                    }

                    function contextOf(el) {
                        let node = el;
                        const parts = [];
                        for (let depth = 0; depth < 5 && node; depth++) {
                            parts.push((node.innerText || node.textContent || '').slice(0, 500));
                            node = node.parentElement;
                        }
                        return parts.join(' ').replace(/\s+/g, ' ').trim();
                    }

                    function hasAny(text, words) {
                        return words.some((word) => text.includes(word));
                    }

                    for (const el of candidates) {
                        if (seen.has(el) || !visible(el)) continue;
                        seen.add(el);

                        const text = textOf(el);
                        if (!text || text.length > 140) continue;
                        if (hasAny(text, closeWords)) continue;

                        const context = contextOf(el);
                        const exactMatch = exactIncludes.some((word) => text.includes(word));
                        const genericMatch = hasAny(text, genericIncludes)
                            && hasAny(context, productContexts)
                            && !hasAny(context, excludeContexts);

                        if (!exactMatch && !genericMatch) continue;

                        try {
                            el.scrollIntoView({ block: 'center', behavior: 'instant' });
                            el.click();
                            clicked++;
                        } catch (e) {}
                    }
                    return clicked;
                }
            """) or 0)
        except Exception:
            return 0

    try:
        page.evaluate("window.scrollTo(0, document.body.scrollHeight * 0.45)")
        page.wait_for_timeout(600)
    except Exception:
        pass
    scroll_to_mount()
    total = 0
    for _ in range(3):
        clicked = click_expand_candidates()
        total += clicked
        if clicked == 0:
            break
        try:
            page.wait_for_timeout(700)
        except Exception:
            pass
    try:
        page.evaluate("window.scrollTo(0, 0)")
        page.wait_for_timeout(400)
    except Exception:
        pass


def expand_naver_detail(page) -> None:
    try:
        page.evaluate(r"""
            async () => {
                await new Promise((resolve) => {
                    let total = 0;
                    const step = 650;
                    const timer = setInterval(() => {
                        const sh = Math.max(document.body.scrollHeight, document.documentElement.scrollHeight);
                        window.scrollBy(0, step);
                        total += step;
                        if (total >= sh + 800) {
                            clearInterval(timer);
                            resolve();
                        }
                    }, 120);
                });
            }
        """)
    except Exception:
        pass

    js = r"""
        () => {
            let clicked = 0;
            const candidates = Array.from(document.querySelectorAll('button, a, div[role="button"], span[role="button"]'));
            for (const el of candidates) {
                const text = (el.innerText || el.textContent || '').replace(/\s+/g, ' ').trim();
                if (text !== '상세정보 펼쳐보기') continue;
                const cs = getComputedStyle(el);
                if (cs.display === 'none' || cs.visibility === 'hidden') continue;
                try {
                    el.scrollIntoView({ block: 'center', behavior: 'instant' });
                    el.click();
                    clicked++;
                } catch (e) {}
            }
            return clicked;
        }
    """
    for _ in range(2):
        try:
            clicked = int(page.evaluate(js) or 0)
        except Exception:
            clicked = 0
        if clicked == 0:
            break
        try:
            page.wait_for_timeout(800)
        except Exception:
            pass
    try:
        page.evaluate("window.scrollTo(0, 0)")
        page.wait_for_timeout(300)
    except Exception:
        pass


def close_blocking_modals(page) -> None:
    close_page_overlays(page)
    try:
        page.evaluate(r"""
            () => {
                const modalTexts = ['상품 신고하기', '신고대상', '신고사유'];
                const roots = Array.from(document.querySelectorAll('[role="dialog"], [class*="modal" i], [class*="popup" i], [class*="layer" i], body'));
                for (const root of roots) {
                    const text = (root.innerText || root.textContent || '').slice(0, 1000);
                    if (!modalTexts.some((word) => text.includes(word))) continue;
                    const buttons = Array.from(root.querySelectorAll('button, a, [role="button"]'));
                    const close = buttons.find((btn) => {
                        const t = (btn.innerText || btn.textContent || btn.getAttribute('aria-label') || '').trim();
                        return ['닫기', '취소', 'close', 'Close', '×', 'X'].some((word) => t.includes(word));
                    });
                    if (close) {
                        close.click();
                        return true;
                    }
                }
                return false;
            }
        """)
        page.wait_for_timeout(300)
    except Exception:
        pass


def focus_detail_start(page, site: str) -> None:
    close_blocking_modals(page)
    if site == "naver":
        try:
            page.evaluate("window.location.hash = 'INTRODUCE'")
            page.wait_for_timeout(900)
        except Exception:
            pass
        try:
            page.evaluate(r"""
                () => {
                    const els = Array.from(document.querySelectorAll('button, a, div, span'));
                    for (const el of els) {
                        const text = (el.innerText || el.textContent || '').replace(/\s+/g, ' ').trim();
                        if (text !== '상세정보') continue;
                        const rect = el.getBoundingClientRect();
                        const cs = getComputedStyle(el);
                        if (cs.display === 'none' || cs.visibility === 'hidden' || rect.width < 10 || rect.height < 10) continue;
                        try {
                            el.scrollIntoView({ block: 'center', behavior: 'instant' });
                            el.click();
                            return true;
                        } catch (e) {}
                    }
                    return false;
                }
            """)
            page.wait_for_timeout(700)
        except Exception:
            pass
    else:
        try:
            page.evaluate("window.scrollTo(0, 0)")
            page.wait_for_timeout(300)
        except Exception:
            pass
    close_blocking_modals(page)


def install_scroll_anchor(page) -> None:
    try:
        page.evaluate(r"""
            () => {
                let marker = document.getElementById('__evidence_capture_anchor');
                if (!marker) {
                    marker = document.createElement('div');
                    marker.id = '__evidence_capture_anchor';
                    marker.style.cssText = 'position:absolute;top:0;left:0;width:1px;height:1px;opacity:0;pointer-events:none;';
                    document.body.insertBefore(marker, document.body.firstChild);
                }
            }
        """)
    except Exception:
        pass


def anchor_y(page) -> float:
    try:
        return float(page.evaluate(
            "(() => { const m = document.getElementById('__evidence_capture_anchor'); return m ? m.getBoundingClientRect().top : 0; })()"
        ) or 0)
    except Exception:
        return 0.0


def scroll_detail_step(page, dy: int) -> float:
    before = anchor_y(page)
    try:
        page.keyboard.press("PageDown")
    except Exception:
        pass
    try:
        page.wait_for_timeout(350)
    except Exception:
        pass
    after = anchor_y(page)
    if before - after > 30:
        return before - after

    try:
        vp = page.viewport_size or {"width": 1280, "height": 800}
        page.mouse.move(vp["width"] // 2, vp["height"] // 2)
        page.mouse.wheel(0, dy)
    except Exception:
        pass
    try:
        page.wait_for_timeout(350)
    except Exception:
        pass
    after = anchor_y(page)
    if before - after > 30:
        return before - after

    try:
        page.evaluate(r"""
            (dy) => {
                window.scrollBy(0, dy);
                document.documentElement.scrollTop += dy;
                document.body.scrollTop += dy;
                document.querySelectorAll('*').forEach((el) => {
                    const cs = getComputedStyle(el);
                    if ((cs.overflowY === 'auto' || cs.overflowY === 'scroll') && el.scrollHeight > el.clientHeight) {
                        el.scrollTop += dy;
                    }
                });
            }
        """, dy)
    except Exception:
        pass
    try:
        page.wait_for_timeout(450)
    except Exception:
        pass
    after = anchor_y(page)
    return before - after


def seller_popup_page(context, fallback):
    for page in reversed(context.pages):
        try:
            title = (page.title() or "").lower()
            url = (page.url or "").lower()
            body = ""
            try:
                body = (page.evaluate("document.body.innerText || ''") or "")[:1000]
            except Exception:
                pass
            if "seller-info" in url or "판매자" in title or all(word in body for word in ["상호명", "대표자", "사업자등록번호"]):
                return page
        except Exception:
            continue
    return fallback


def capture_seller_info(page, context, folder: Path, base: str, job: dict, url: str, wait_if_missing: bool = True, use_utck: bool = True) -> dict | None:
    seller_path = folder / "02_판매자정보.png"
    if detect_site(url) == "naver":
        if not wait_if_missing:
            return None
        action = wait_for_manual(
            job,
            "네이버 판매자정보 팝업을 직접 띄우고, 그 팝업 창을 한 번 클릭한 뒤 '준비 완료'를 누르세요.",
            url,
        )
        if action == "continue":
            target_page = seller_popup_page(context, page)
            try:
                target_page.bring_to_front()
                target_page.wait_for_load_state("domcontentloaded", timeout=5000)
                target_page.wait_for_timeout(500)
            except Exception:
                pass
            if capture_browser_view(target_page, seller_path, with_clock=use_utck):
                return {"title": "판매자정보", "kind": "판매자정보", "path": str(seller_path), "captured_at": now_text()}
        log(job, "네이버 판매자정보 팝업 창을 찾지 못했습니다. 팝업 창을 띄운 뒤 그 창을 클릭해야 합니다.", "warn")
        return None

    popup = None
    clicked = False
    try:
        with context.expect_page(timeout=3500) as popup_info:
            clicked = try_click_text(page, ["판매자정보", "판매자 정보", "사업자정보", "사업자 정보"])
        popup = popup_info.value
        popup.wait_for_load_state("domcontentloaded", timeout=8000)
    except Exception:
        if not clicked:
            clicked = try_click_text(page, ["판매자정보", "판매자 정보", "사업자정보", "사업자 정보"])

    if popup:
        popup.bring_to_front()
        popup.wait_for_timeout(800)
        target_page = try_open_seller_detail(popup, context)
        if capture_seller_popup_window(seller_path, with_clock=use_utck) or capture_view(target_page, seller_path, prefer_active=True, with_clock=use_utck):
            try:
                popup.close()
            except Exception:
                pass
            return {"title": "판매자정보", "kind": "판매자정보", "path": str(seller_path), "captured_at": now_text()}

    if clicked:
        try:
            page.wait_for_timeout(900)
        except Exception:
            pass
        target_page = try_open_seller_detail(page, context)
        if capture_seller_popup_window(seller_path, with_clock=use_utck) or capture_view(target_page, seller_path, prefer_active=True, with_clock=use_utck):
            return {"title": "판매자정보", "kind": "판매자정보", "path": str(seller_path), "captured_at": now_text()}

    if not wait_if_missing:
        return None

    action = wait_for_manual(job, "판매자 상세정보 화면까지 직접 열고 '준비 완료'를 누르세요.", url)
    manual_page = context.pages[-1] if context.pages else page
    if action == "continue" and (capture_seller_popup_window(seller_path, with_clock=use_utck) or capture_view(manual_page, seller_path, prefer_active=True, with_clock=use_utck)):
        return {"title": "판매자정보", "kind": "판매자정보", "path": str(seller_path), "captured_at": now_text()}
    return None


def capture_detail_chunks(page, folder: Path, job: dict, url: str, use_utck: bool = True) -> list[dict]:
    captures = []
    site = detect_site(url)
    try:
        page.bring_to_front()
        page.evaluate("window.scrollTo(0, 0)")
        page.wait_for_timeout(500)
    except Exception:
        pass
    if site == "naver":
        expand_naver_detail(page)
    else:
        expand_detail(page)
    focus_detail_start(page, site)
    install_scroll_anchor(page)

    stable = 0
    for n in range(1, 36):
        if job.get("cancel"):
            break
        close_blocking_modals(page)
        path = folder / f"상세페이지_{n:03d}.png"
        if capture_view(page, path, with_clock=use_utck):
            captures.append({
                "title": f"상세페이지 {n}",
                "kind": "상세페이지",
                "path": str(path),
                "captured_at": now_text(),
            })
        try:
            viewport_h = int(page.evaluate("window.innerHeight || 800") or 800)
            actual = scroll_detail_step(page, max(300, viewport_h - 180))
            if actual < 30:
                stable += 1
            else:
                stable = 0
            if stable >= 2:
                break
        except Exception:
            break
    try:
        page.evaluate("document.getElementById('__evidence_capture_anchor')?.remove()")
    except Exception:
        pass
    return captures


def capture_worker(job_id: str, items: list[dict]) -> None:
    job = jobs[job_id]
    options = job.get("options") or {}
    include_first = options.get("include_first", True)
    include_seller = options.get("include_seller", True)
    save_print_pdf = options.get("save_print_pdf", True)
    keep_png = options.get("keep_png", True)
    keep_log = options.get("keep_log", True)
    use_utck = options.get("use_utck", True)
    wait_seller = options.get("wait_seller", True)
    capture_mode = options.get("capture_mode", "mixed")
    job_folder = CAPTURE_DIR / f"{datetime.now().strftime('%Y%m%d')}_{job_id}"
    job_folder.mkdir(parents=True, exist_ok=True)
    job["folder_name"] = job_folder.name
    job["folder_path"] = str(job_folder)
    job["status"] = "running"

    utck_ok = launch_or_find_utck() if use_utck else False
    if use_utck:
        log(job, "UTCk 시간창 확인 완료" if utck_ok else "UTCk.exe를 찾지 못했습니다. 우측 하단 시간 박스로 대체합니다.", "ok" if utck_ok else "warn")
    else:
        log(job, "UTCk 시간창 함께 캡쳐 옵션이 꺼져 있습니다.", "info")

    try:
        with sync_playwright() as p:
            browser = p.chromium.connect_over_cdp(CDP_URL)
            context = browser.contexts[0] if browser.contexts else browser.new_context(locale="ko-KR")
            log(job, "Chrome 연결 완료", "ok")

            for idx, item in enumerate(items, start=1):
                if job.get("cancel"):
                    break
                url = item["url"]
                base = safe_name(item.get("filename") or auto_filename(url, idx), f"capture_{idx:03d}")
                site = detect_site(url)
                folder = job_folder / f"{idx:03d}_{base}"
                raw_folder = folder / "원본이미지"
                raw_folder.mkdir(parents=True, exist_ok=True)

                result = {
                    "idx": idx,
                    "base": base,
                    "site": site,
                    "url": url,
                    "status": "running",
                    "files": [],
                }
                job["results"].append(result)
                job["current"] = result
                log(job, f"[{idx}/{len(items)}] {url}", "info")

                page = None
                captures: list[dict] = []
                try:
                    page = context.new_page()
                    page.goto(url, wait_until="domcontentloaded", timeout=45000)
                    try:
                        page.wait_for_load_state("networkidle", timeout=10000)
                    except PlaywrightTimeoutError:
                        pass
                    page.bring_to_front()
                    page.wait_for_timeout(1200)
                    resize_chrome_to_portrait(page)

                    if capture_mode == "manual":
                        action = wait_for_manual(job, "로그인/팝업/캡챠를 확인한 뒤 '준비 완료'를 누르세요.", url)
                        if action == "skip":
                            result["status"] = "skipped"
                            continue

                    if include_first:
                        first_path = raw_folder / "01_상품첫화면.png"
                        close_page_overlays(page)
                        try:
                            page.evaluate("window.scrollTo(0, 0)")
                            page.wait_for_timeout(500)
                        except Exception:
                            pass
                        if capture_view(page, first_path, with_clock=use_utck):
                            captures.append({"title": "상품 첫 화면", "kind": "상품 첫 화면", "path": str(first_path), "captured_at": now_text()})
                            result["files"].append({"name": first_path.name, "kind": "상품 첫 화면"})
                            log(job, "상품 첫 화면 저장 완료", "ok")

                    if include_seller and site == "naver":
                        seller = capture_seller_info(page, context, raw_folder, base, job, url, wait_if_missing=wait_seller, use_utck=use_utck)
                        if seller:
                            captures.append(seller)
                            result["files"].append({"name": "02_판매자정보.png", "kind": "판매자정보"})
                            log(job, "판매자정보 저장 완료", "ok")
                            close_page_overlays(page)
                        else:
                            log(job, "판매자정보를 저장하지 못했습니다.", "warn")
                    elif include_seller:
                        log(job, "네이버 외 사이트는 판매자정보를 상세페이지 캡쳐에 포함합니다.", "info")

                    close_page_overlays(page)
                    detail_captures = capture_detail_chunks(page, raw_folder, job, url, use_utck=use_utck)
                    captures.extend(detail_captures)
                    log(job, f"상세페이지 {len(detail_captures)}장 저장 완료", "ok")

                    pdf = build_integrated_pdf(folder, base, url, site, captures)
                    result["pdf"] = f"{job_folder.name}/{folder.name}/{pdf.name}"
                    result["files"].append({"name": pdf.name, "kind": "통합 PDF"})
                    log(job, "통합 PDF 생성 완료", "ok")

                    print_pdf = None
                    if save_print_pdf:
                        print_pdf = save_chrome_print_pdf(page, folder, base, job)
                        if print_pdf:
                            result["print_pdf"] = f"{job_folder.name}/{folder.name}/{print_pdf.name}"
                            result["files"].append({"name": print_pdf.name, "kind": "크롬 페이지 인쇄 PDF"})
                            log(job, "크롬 페이지 인쇄 PDF 저장 완료", "ok")

                    result["status"] = "done"

                    metadata = {
                        "url": url,
                        "base": base,
                        "site": site,
                        "created_at": now_text(),
                        "captures": captures,
                        "pdf": str(pdf),
                        "print_pdf": str(print_pdf) if save_print_pdf and print_pdf else None,
                    }
                    (folder / "metadata.json").write_text(json.dumps(metadata, ensure_ascii=False, indent=2), encoding="utf-8")
                    if keep_log:
                        (folder / "log.txt").write_text("\n".join(f'[{x["time"]}] {x["level"]}: {x["message"]}' for x in job["log"]), encoding="utf-8")
                    if not keep_png:
                        shutil.rmtree(raw_folder, ignore_errors=True)
                except Exception as exc:
                    result["status"] = "failed"
                    result["error"] = str(exc)
                    log(job, f"실패: {str(exc)[:180]}", "err")
                finally:
                    try:
                        if page:
                            page.close()
                    except Exception:
                        pass
                    job["done"] = idx

            job["status"] = "done"
            log(job, "전체 작업 완료", "ok")
    except Exception as exc:
        job["status"] = "failed"
        log(job, f"Chrome 연결 또는 캡쳐 엔진 오류: {exc}", "err")


HTML = r"""
<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>증거 캡쳐 도구</title>
<style>
:root{--bg:#f4f6f8;--panel:#fff;--line:#d9dee5;--text:#17202a;--muted:#657282;--blue:#1e67d1;--green:#14855a;--red:#c93838;--amber:#a66300;--ink:#101418}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--text);font-family:"Malgun Gothic","Segoe UI",Arial,sans-serif;font-size:14px}button,input,select{font:inherit}.app{min-height:100vh;display:grid;grid-template-rows:56px 1fr}.topbar{display:flex;align-items:center;gap:18px;padding:0 22px;background:var(--panel);border-bottom:1px solid var(--line)}.brand{font-weight:700;font-size:17px;min-width:220px}.status{display:flex;gap:16px;flex:1;color:var(--muted);font-size:13px}.dot{display:inline-block;width:8px;height:8px;border-radius:50%;background:#b9c1cc;margin-right:6px}.dot.ok{background:var(--green)}.dot.warn{background:var(--amber)}.main{display:grid;grid-template-columns:320px 1fr 360px;min-height:0}.side,.work,.preview{overflow:auto;min-width:0}.side,.preview{background:var(--panel);padding:18px}.side{border-right:1px solid var(--line)}.preview{border-left:1px solid var(--line)}.work{padding:18px}h2{font-size:15px;margin:0 0 10px}.section{margin-bottom:22px}.upload{border:1px dashed #b9c1cc;background:#fbfcfd;border-radius:8px;min-height:118px;display:grid;place-items:center;text-align:center;padding:18px;color:var(--muted);cursor:pointer}.upload strong{display:block;color:var(--text);margin-bottom:6px}.field{display:grid;gap:6px;margin-bottom:12px}.field label{font-size:12px;color:var(--muted)}input,select{width:100%;height:36px;border:1px solid var(--line);border-radius:6px;padding:0 10px;background:#fff}.checkline{display:flex;align-items:center;gap:8px;margin:8px 0;font-size:13px}.checkline input{width:16px;height:16px}.btn-row{display:flex;flex-wrap:wrap;gap:8px}.btn{height:36px;border:1px solid #b9c1cc;border-radius:6px;background:#fff;color:var(--text);padding:0 12px;display:inline-flex;align-items:center;justify-content:center;gap:7px;cursor:pointer;white-space:nowrap}.btn.primary{background:var(--blue);border-color:var(--blue);color:#fff;font-weight:700}.btn.danger{color:var(--red);border-color:#efb8b8}.summary{display:grid;grid-template-columns:repeat(4,minmax(110px,1fr));gap:10px;margin-bottom:14px}.metric{background:#fff;border:1px solid var(--line);border-radius:8px;padding:12px;min-height:74px}.metric span{display:block;color:var(--muted);font-size:12px;margin-bottom:8px}.metric strong{font-size:22px}.assist{border:1px solid #ffd591;background:#fff8eb;border-radius:8px;padding:14px;margin-bottom:14px;display:none;gap:10px}.assist.show{display:grid}.assist-title{font-weight:700;color:#764600}.url{color:var(--muted);font-size:12px;word-break:break-all;max-width:420px}.toolbar{display:flex;justify-content:space-between;align-items:center;margin-bottom:10px}table{width:100%;border-collapse:collapse;background:#fff;border:1px solid var(--line);border-radius:8px;overflow:hidden}th,td{padding:10px 12px;border-bottom:1px solid var(--line);text-align:left;vertical-align:middle}th{background:#f9fafb;color:var(--muted);font-size:12px}tr:last-child td{border-bottom:0}.badge{display:inline-flex;align-items:center;justify-content:center;min-width:66px;height:24px;border-radius:5px;font-size:12px;font-weight:700;background:#eef2f6;color:var(--muted)}.badge.ok{background:#e4f5ee;color:var(--green)}.badge.wait{background:#fff0d9;color:var(--amber)}.badge.run{background:#e7efff;color:var(--blue)}.badge.err{background:#fee2e2;color:#991b1b}.steps{display:grid;grid-template-columns:repeat(4,28px);gap:6px}.step{width:28px;height:28px;border-radius:6px;display:grid;place-items:center;border:1px solid var(--line);background:#fff;color:var(--muted);font-size:12px;font-weight:700}.step.done{background:var(--green);border-color:var(--green);color:#fff}.step.active{background:var(--blue);border-color:var(--blue);color:#fff}.log{background:#101418;color:#dbe1ea;border-radius:8px;padding:12px;height:190px;overflow:auto;font-family:Consolas,monospace;font-size:12px;line-height:1.65}.log .ok{color:#86efac}.log .err{color:#fca5a5}.log .wait,.log .warn{color:#fbbf24}.mini{display:flex;align-items:center;justify-content:space-between;gap:10px;border:1px solid var(--line);border-radius:7px;padding:9px 10px;background:#fff;margin-bottom:8px}.pdfbox{border:1px solid #b9c1cc;background:#fff;aspect-ratio:297/210;width:min(100%,300px);margin:0 auto 14px;box-shadow:0 8px 22px rgba(17,24,39,.08);padding:13px}.pdfhead{border-bottom:1px solid var(--line);padding-bottom:6px;font-size:8px;color:var(--muted);line-height:1.45}.pdfbody{height:150px;border:1px solid var(--line);margin-top:8px;background:linear-gradient(#f8fafc,#eef2f6);position:relative}.clock{position:absolute;left:auto;right:12px;bottom:12px;width:105px;height:32px;background:#050505;color:#16ff40;font-family:Consolas,monospace;font-size:8px;display:grid;place-items:center;text-align:center}.hidden{display:none}@media(max-width:1120px){.main{grid-template-columns:300px 1fr}.preview{display:none}}@media(max-width:760px){.main{grid-template-columns:1fr}.side{border-right:0;border-bottom:1px solid var(--line)}.summary{grid-template-columns:repeat(2,minmax(120px,1fr))}table{min-width:760px}.topbar{height:auto;min-height:56px;align-items:flex-start;flex-direction:column;padding:12px 16px}.status{overflow-x:auto;width:100%}}
</style>
</head>
<body>
<div class="app">
<header class="topbar">
  <div class="brand">증거 캡쳐 도구</div>
  <div class="status">
    <span><span class="dot {{ 'ok' if cdp_ready else 'warn' }}"></span>Chrome {{ '연결 가능' if cdp_ready else '연결 필요' }}</span>
    <span><span class="dot {{ 'ok' if utck_ready else 'warn' }}"></span>UTCk {{ '확인됨' if utck_ready else '확인 필요' }}</span>
    <span><span class="dot warn"></span>네이버 판매자정보 수동 가능</span>
  </div>
  <button class="btn" onclick="location.reload()">상태 확인</button>
</header>
<main class="main">
<aside class="side">
  <section class="section">
    <h2>엑셀 업로드</h2>
    <label class="upload" for="excelFile"><div><strong id="uploadName">엑셀 파일 선택</strong>filename, URL 두 열만 사용</div></label>
    <input id="excelFile" class="hidden" type="file" accept=".xlsx,.xls" onchange="uploadExcel(this.files[0])">
    <div style="margin-top:10px"><a href="/api/template">템플릿 다운로드</a></div>
  </section>
  <section class="section">
    <h2>저장 설정</h2>
    <div class="field"><label>저장 위치</label><input value="{{ capture_dir }}" readonly></div>
    <div class="field"><label>저장 형식</label><select><option>A4 가로, 통합 PDF</option></select></div>
    <label class="checkline"><input id="keepPng" type="checkbox" checked> 원본 PNG 함께 저장</label>
    <label class="checkline"><input id="keepLog" type="checkbox" checked> 작업 로그 저장</label>
    <label class="checkline"><input id="includeFirst" type="checkbox" checked> 상품 첫 화면 별도 포함</label>
    <label class="checkline"><input id="includeSeller" type="checkbox" checked> 네이버 판매자정보 별도 포함</label>
    <label class="checkline"><input id="savePrintPdf" type="checkbox" checked> 크롬 페이지 인쇄 PDF 별도 저장</label>
  </section>
  <section class="section">
    <h2>캡쳐 방식</h2>
    <div class="field"><label>사이트 처리</label><select id="captureMode"><option value="mixed">자동 진행, 네이버 판매자정보만 수동</option><option value="manual">캡쳐 전 매번 확인</option><option value="auto">전체 자동 시도</option></select></div>
    <label class="checkline"><input id="useUtck" type="checkbox" checked> UTCk 시간창 함께 캡쳐</label>
    <label class="checkline"><input id="waitSeller" type="checkbox" checked> 네이버 판매자정보 대기</label>
  </section>
  <div class="btn-row">
    <button class="btn primary" onclick="startCapture()">캡쳐 시작</button>
    <button class="btn danger" onclick="cancelJob()">중지</button>
    <button class="btn" onclick="openCaptures()">결과 폴더</button>
  </div>
</aside>
<section class="work">
  <div class="summary">
    <div class="metric"><span>전체 URL</span><strong id="mTotal">0</strong></div>
    <div class="metric"><span>완료</span><strong id="mDone">0</strong></div>
    <div class="metric"><span>반자동 대기</span><strong id="mWait">0</strong></div>
    <div class="metric"><span>PDF 생성</span><strong id="mPdf">0</strong></div>
  </div>
  <div id="assist" class="assist">
    <div class="assist-title" id="assistTitle">반자동 확인 필요</div>
    <div class="url" id="assistUrl"></div>
    <div class="btn-row">
      <button class="btn primary" onclick="manualAction('continue')">준비 완료</button>
      <button class="btn" onclick="manualAction('skip')">건너뛰기</button>
    </div>
  </div>
  <div class="toolbar"><h2>작업 목록</h2><span id="stateText">대기 중</span></div>
  <table>
    <thead><tr><th style="width:80px">번호</th><th>URL</th><th style="width:110px">사이트</th><th style="width:110px">상태</th><th style="width:130px">결과</th></tr></thead>
    <tbody id="rows"><tr><td colspan="5">엑셀을 업로드하세요.</td></tr></tbody>
  </table>
  <section class="section" style="margin-top:18px">
    <h2>진행 기록</h2>
    <div class="log" id="log"></div>
  </section>
</section>
<aside class="preview">
  <h2>통합 PDF 구성</h2>
  <div class="pdfbox"><div class="pdfbody"><div class="clock">대한민국<br>UTCk 시간</div></div></div>
  <div class="mini"><strong>01 상품 첫 화면</strong><span>캡쳐 그대로</span></div>
  <div class="mini"><strong>02 판매자정보</strong><span>캡쳐 그대로</span></div>
  <div class="mini"><strong>03 상세페이지</strong><span>A4 가로 배치</span></div>
  <div class="mini"><strong>04 크롬 인쇄 PDF</strong><span>URL별 별도 저장</span></div>
</aside>
</main>
</div>
<script>
let excelData = [];
let jobId = null;
let timer = null;

async function uploadExcel(file){
  if(!file) return;
  document.getElementById('uploadName').textContent = file.name;
  const fd = new FormData();
  fd.append('file', file);
  const res = await fetch('/api/parse-excel', {method:'POST', body:fd});
  const data = await res.json();
  if(data.error){ alert(data.error); return; }
  excelData = data.rows;
  renderRows(excelData.map((x,i)=>({idx:i+1, base:x.filename || '(자동)', url:x.url, site:'-', status:'ready'})));
  updateMetrics({total:excelData.length, done:0, wait:0, pdf:0});
}

function renderRows(rows){
  const body = document.getElementById('rows');
  if(!rows.length){ body.innerHTML = '<tr><td colspan="5">작업이 없습니다.</td></tr>'; return; }
  body.innerHTML = rows.map(r => {
    const pdf = r.pdf ? `<a class="btn" href="/captures/${r.pdf}" target="_blank">PDF 보기</a>` : '';
    const printPdf = r.print_pdf ? `<a class="btn" href="/captures/${r.print_pdf}" target="_blank">인쇄 PDF</a>` : '';
    const cls = r.status === 'done' ? 'ok' : r.status === 'failed' ? 'err' : r.status === 'running' ? 'run' : r.status === 'skipped' ? 'wait' : '';
    return `<tr><td>${r.idx || ''}</td><td><div>${r.base || ''}</div><div class="url">${r.url || ''}</div></td><td>${r.site || '-'}</td><td><span class="badge ${cls}">${r.status || 'ready'}</span></td><td>${pdf} ${printPdf}</td></tr>`;
  }).join('');
}

function updateMetrics(m){
  document.getElementById('mTotal').textContent = m.total || 0;
  document.getElementById('mDone').textContent = m.done || 0;
  document.getElementById('mWait').textContent = m.wait || 0;
  document.getElementById('mPdf').textContent = m.pdf || 0;
}

async function startCapture(){
  if(!excelData.length){ alert('엑셀을 먼저 업로드하세요.'); return; }
  const options = {
    keep_png: document.getElementById('keepPng').checked,
    keep_log: document.getElementById('keepLog').checked,
    include_first: document.getElementById('includeFirst').checked,
    include_seller: document.getElementById('includeSeller').checked,
    save_print_pdf: document.getElementById('savePrintPdf').checked,
    use_utck: document.getElementById('useUtck').checked,
    wait_seller: document.getElementById('waitSeller').checked,
    capture_mode: document.getElementById('captureMode').value
  };
  const res = await fetch('/api/capture', {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({items:excelData, options})});
  const data = await res.json();
  if(data.error){ alert(data.error); return; }
  jobId = data.job_id;
  poll();
  timer = setInterval(poll, 1200);
}

async function poll(){
  if(!jobId) return;
  const res = await fetch('/api/status/' + jobId);
  const data = await res.json();
  document.getElementById('stateText').textContent = data.status;
  renderRows(data.results || []);
  const done = (data.results || []).filter(x=>x.status === 'done').length;
  const pdf = (data.results || []).filter(x=>x.pdf).length;
  updateMetrics({total:data.total || 0, done, wait:data.manual ? 1 : 0, pdf});
  document.getElementById('log').innerHTML = (data.log || []).map(x=>`<div class="${x.level}">[${x.time}] ${x.message}</div>`).join('');
  const assist = document.getElementById('assist');
  if(data.manual && data.manual.pending){
    assist.classList.add('show');
    document.getElementById('assistTitle').textContent = data.manual.prompt;
    document.getElementById('assistUrl').textContent = data.manual.url || '';
  } else {
    assist.classList.remove('show');
  }
  if(['done','failed'].includes(data.status) && timer){ clearInterval(timer); timer = null; }
}

async function manualAction(action){
  if(!jobId) return;
  await fetch('/api/manual-action/' + jobId, {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({action})});
  poll();
}

async function cancelJob(){
  if(!jobId) return;
  await fetch('/api/cancel/' + jobId, {method:'POST'});
}

async function openCaptures(){
  await fetch('/api/open-folder');
}
</script>
</body>
</html>
"""


def check_cdp() -> bool:
    import urllib.request
    try:
        with urllib.request.urlopen(CDP_URL + "/json/version", timeout=1) as res:
            return res.status == 200
    except Exception:
        return False


@app.route("/")
def index():
    return render_template_string(
        HTML,
        cdp_ready=check_cdp(),
        utck_ready=find_utck_window() is not None or find_utck_exe() is not None,
        capture_dir=str(CAPTURE_DIR),
    )


@app.route("/api/template")
def template():
    return send_file(
        io.BytesIO(create_template_bytes()),
        as_attachment=True,
        download_name="webcapture_template.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/api/parse-excel", methods=["POST"])
def parse_excel():
    file = request.files.get("file")
    if not file:
        return jsonify({"error": "엑셀 파일이 없습니다."}), 400
    try:
        rows = parse_excel_file(file)
        return jsonify({"rows": rows})
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.route("/api/capture", methods=["POST"])
def start_capture():
    data = request.get_json(force=True)
    items = data.get("items") or []
    options = data.get("options") or {}
    if not items:
        return jsonify({"error": "URL 목록이 없습니다."}), 400
    if not check_cdp():
        return jsonify({"error": "Chrome 연결이 필요합니다. run-chrome.bat을 먼저 실행하세요."}), 400
    job_id = uuid.uuid4().hex[:10]
    jobs[job_id] = {
        "id": job_id,
        "status": "queued",
        "total": len(items),
        "done": 0,
        "results": [],
        "log": [],
        "manual": None,
        "cancel": False,
        "options": {
            "keep_png": bool(options.get("keep_png", True)),
            "keep_log": bool(options.get("keep_log", True)),
            "include_first": bool(options.get("include_first", True)),
            "include_seller": bool(options.get("include_seller", True)),
            "save_print_pdf": bool(options.get("save_print_pdf", True)),
            "use_utck": bool(options.get("use_utck", True)),
            "wait_seller": bool(options.get("wait_seller", True)),
            "capture_mode": options.get("capture_mode", "mixed") if options.get("capture_mode") in {"mixed", "manual", "auto"} else "mixed",
        },
    }
    thread = threading.Thread(target=capture_worker, args=(job_id, items), daemon=True)
    thread.start()
    return jsonify({"job_id": job_id})


@app.route("/api/status/<job_id>")
def status(job_id):
    job = jobs.get(job_id)
    if not job:
        return jsonify({"error": "작업을 찾지 못했습니다."}), 404
    return jsonify(job)


@app.route("/api/manual-action/<job_id>", methods=["POST"])
def manual_action(job_id):
    job = jobs.get(job_id)
    if not job:
        return jsonify({"error": "작업을 찾지 못했습니다."}), 404
    action = (request.get_json(force=True).get("action") or "").strip()
    if action not in {"continue", "skip"}:
        return jsonify({"error": "잘못된 동작입니다."}), 400
    job["manual_action"] = action
    return jsonify({"ok": True})


@app.route("/api/cancel/<job_id>", methods=["POST"])
def cancel(job_id):
    job = jobs.get(job_id)
    if job:
        job["cancel"] = True
    return jsonify({"ok": True})


@app.route("/api/open-folder")
def open_folder():
    try:
        os.startfile(str(CAPTURE_DIR))
    except Exception:
        pass
    return jsonify({"ok": True})


@app.route("/captures/<path:filename>")
def captures(filename):
    return send_from_directory(CAPTURE_DIR, filename)


if __name__ == "__main__":
    def find_free_port(start: int = DEFAULT_PORT, limit: int = 80) -> int:
        env_port = os.environ.get("EVIDENCE_CAPTURE_PORT")
        if env_port:
            return int(env_port)
        for port in range(start, start + limit):
            with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
                sock.settimeout(0.2)
                if sock.connect_ex(("127.0.0.1", port)) != 0:
                    return port
        raise RuntimeError("사용 가능한 포트를 찾지 못했습니다.")

    port = find_free_port()
    url = f"http://localhost:{port}"
    print(f"Evidence Capture: {url}")
    threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    app.run(host="127.0.0.1", port=port, debug=False, threaded=True)
