# -*- coding: utf-8 -*-

import os
import sys
from pathlib import Path
import glob
import re
import time
import shutil
import zipfile
import traceback
import urllib.request
import base64
import io
import html as html_lib
import subprocess
import ctypes
import tempfile
import uuid
from datetime import datetime, timedelta
from urllib.parse import quote, urlparse


def _ensure_python_package(import_name, pip_name=None):
    try:
        __import__(import_name)
        return
    except ModuleNotFoundError as exc:
        if exc.name != import_name:
            raise

    package_name = pip_name or import_name
    print(f"필수 파이썬 패키지가 없습니다: {package_name} - 자동 설치를 시도합니다.")
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", package_name])
    except Exception:
        subprocess.check_call([sys.executable, "-m", "ensurepip", "--upgrade"])
        subprocess.check_call([sys.executable, "-m", "pip", "install", package_name])


_ensure_python_package("openpyxl")
_ensure_python_package("pyperclip")
_ensure_python_package("bs4", "beautifulsoup4")
_ensure_python_package("playwright")

import openpyxl
import pyperclip
from bs4 import BeautifulSoup

from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


class TeeTextStream:
    def __init__(self, *streams):
        self.streams = [s for s in streams if s is not None]
        self.encoding = getattr(self.streams[0], "encoding", "utf-8") if self.streams else "utf-8"
        self.errors = getattr(self.streams[0], "errors", "replace") if self.streams else "replace"

    def write(self, text):
        for stream in self.streams:
            try:
                stream.write(text)
            except Exception:
                pass
        return len(text)

    def flush(self):
        for stream in self.streams:
            try:
                stream.flush()
            except Exception:
                pass

    def isatty(self):
        try:
            return bool(self.streams and self.streams[0].isatty())
        except Exception:
            return False

    def reconfigure(self, **kwargs):
        for stream in self.streams:
            try:
                stream.reconfigure(**kwargs)
            except Exception:
                pass


_REPORT_FILE_HANDLE = None


def get_app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def setup_daily_report_logging():
    """Save the day's console display to report/YYYY-MM-DD.txt."""
    global _REPORT_FILE_HANDLE

    try:
        report_dir = os.path.join(get_app_dir(), "report")
        os.makedirs(report_dir, exist_ok=True)

        report_file = os.path.join(report_dir, datetime.now().strftime("%Y-%m-%d") + ".txt")
        _REPORT_FILE_HANDLE = open(report_file, "a", encoding="utf-8", errors="replace")

        original_stdout = sys.stdout
        original_stderr = sys.stderr
        sys.stdout = TeeTextStream(original_stdout, _REPORT_FILE_HANDLE)
        sys.stderr = TeeTextStream(original_stderr, _REPORT_FILE_HANDLE)

        print("=" * 70)
        print("실행 로그 저장:", report_file)
        print("시작 시간:", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        print("=" * 70)
        return report_file
    except Exception as e:
        try:
            print("report 로그 파일 생성 실패:", str(e)[:120])
        except Exception:
            pass
        return None


# =========================================================
# 설정
# =========================================================

EXCEL_FILE = r"N:\개인\post\blog.xlsx"
BACKUP_DIR = r"N:\개인\post\backup"
CHROME_PROFILE_DIR = r"C:\tistory_chrome_profile"
THUMB_DIR = "D:/thumb"
BODY_IMAGE_DIR = "D:/thumb/body"

# 본문 이미지를 티스토리 툴바로 올리기 전에 WebP로 변환
CONVERT_BODY_IMAGES_TO_WEBP = True
BODY_WEBP_QUALITY = 85
BODY_WEBP_LOSSLESS = False

# Keep the representative image as PNG. Tistory accepts it reliably and it
# avoids tiny/blank WebP thumbnails being reused as the cover image.
CONVERT_THUMB_IMAGE_TO_WEBP = False
THUMB_WEBP_QUALITY = 85
THUMB_WEBP_LOSSLESS = False

# 본문 base64 이미지를 D:/thumb/body에 저장한 뒤 티스토리 에디터 이미지 업로드로 CDN URL을 얻어 교체
UPLOAD_BODY_IMAGES_TO_TISTORY = True
REMOVE_BODY_BASE64_IMAGES = True
DEBUG_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug")

WAIT_TIME = 15
BLOG_WRITE_URL = ""


def print_runtime_directories(target_sheets=None):
    print("=" * 70)
    print("사용 디렉터리")
    print("프로그램:", os.path.dirname(os.path.abspath(__file__)))
    print("엑셀:", EXCEL_FILE)
    print("엑셀 백업:", BACKUP_DIR)
    print("실행 로그:", os.path.join(os.path.dirname(os.path.abspath(__file__)), "report"))
    print("크롬 프로필:", CHROME_PROFILE_DIR)
    print("대표이미지:", THUMB_DIR)
    print("본문이미지:", BODY_IMAGE_DIR)
    for ws in target_sheets or []:
        try:
            data_dir = str(get_b1_data_folder(ws))
            print(f"[{ws.title}] HTML:", data_dir)
            print(f"[{ws.title}] 디버그:", os.path.join(data_dir, "debug"))
        except Exception as e:
            print(f"[{ws.title}] 디렉터리 확인 실패:", str(e)[:120])
    print("=" * 70)


def close_native_file_dialogs(reason=""):
    """Close leftover Windows file-open dialogs created by image upload clicks."""
    if os.name != "nt":
        return 0

    try:
        user32 = ctypes.windll.user32
        EnumWindows = user32.EnumWindows
        IsWindowVisible = user32.IsWindowVisible
        GetWindowTextW = user32.GetWindowTextW
        GetClassNameW = user32.GetClassNameW
        PostMessageW = user32.PostMessageW
        WM_CLOSE = 0x0010

        targets = []

        @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
        def enum_proc(hwnd, _):
            try:
                if not IsWindowVisible(hwnd):
                    return True

                title_buf = ctypes.create_unicode_buffer(512)
                class_buf = ctypes.create_unicode_buffer(256)
                GetWindowTextW(hwnd, title_buf, 512)
                GetClassNameW(hwnd, class_buf, 256)

                title = (title_buf.value or "").strip()
                cls = (class_buf.value or "").strip()
                lowered = title.lower()

                if cls == "#32770" and (
                    title in ("열기", "파일 열기", "파일 선택")
                    or "open" in lowered
                    or "upload" in lowered
                    or "파일" in title
                    or "선택" in title
                ):
                    targets.append((hwnd, title, cls))
            except Exception:
                pass
            return True

        EnumWindows(enum_proc, None)

        for hwnd, title, _ in targets:
            try:
                PostMessageW(hwnd, WM_CLOSE, 0, 0)
                print("남은 파일 선택창 닫음:", title or "(제목 없음)", reason)
            except Exception:
                pass

        return len(targets)
    except Exception:
        return 0


def prepare_file_upload_automation(driver, image_path):
    """Arm Playwright filechooser handling before a click that may open a file dialog."""
    try:
        driver._pending_file_upload_path = image_path
        driver._filechooser_upload_used = False
    except Exception:
        pass
    close_native_file_dialogs("before_upload")


def clear_file_upload_automation(driver):
    try:
        driver._pending_file_upload_path = None
    except Exception:
        pass
    close_native_file_dialogs("after_upload")


# =========================================================
# Playwright Selenium 호환 레이어
# =========================================================

class By:
    XPATH = "xpath"
    CSS_SELECTOR = "css selector"
    TAG_NAME = "tag name"
    ID = "id"


class Keys:
    CONTROL = "__CONTROL__"
    DELETE = "__DELETE__"
    ENTER = "__ENTER__"
    ESCAPE = "__ESCAPE__"


class PlaywrightAlert:
    def __init__(self, dialog=None):
        self._dialog = dialog
        self.text = getattr(dialog, "message", "") if dialog else ""

    def dismiss(self):
        try:
            if self._dialog:
                self._dialog.dismiss()
        except Exception:
            pass

    def accept(self):
        try:
            if self._dialog:
                self._dialog.accept()
        except Exception:
            pass


class PlaywrightSwitchTo:
    def __init__(self, driver):
        self.driver = driver

    def default_content(self):
        self.driver._frame = self.driver.page.main_frame

    def frame(self, iframe_element):
        frame = iframe_element.content_frame()
        if frame is None:
            raise Exception("iframe content frame을 찾을 수 없습니다.")
        self.driver._frame = frame

    @property
    def alert(self):
        dialog = self.driver._last_dialog
        if dialog is None:
            raise Exception("alert 없음")
        self.driver._last_dialog = None
        return PlaywrightAlert(dialog)


class PlaywrightElement:
    def __init__(self, driver, handle):
        self.driver = driver
        self.handle = handle

    def click(self):
        try:
            self.handle.click(timeout=5000)
        except Exception:
            self.driver._eval_on_handle(
                self.handle,
                "el => { el.scrollIntoView({block:'center'}); el.click(); }"
            )

    def send_keys(self, *values):
        text = "".join("" if v is None else str(v) for v in values)
        try:
            input_type = (self.get_attribute("type") or "").lower()
            tag = (self.driver._eval_on_handle(self.handle, "el => el.tagName") or "").lower()
        except Exception:
            input_type = ""
            tag = ""

        if input_type == "file":
            paths = [v for v in values if v and str(v) not in (Keys.CONTROL, Keys.DELETE, Keys.ENTER, Keys.ESCAPE)]
            if paths:
                self.handle.set_input_files(str(paths[-1]))
                close_native_file_dialogs("element_set_input_files")
            return

        try:
            self.handle.click(timeout=3000)
        except Exception:
            pass

        if Keys.CONTROL in values and any(str(v).lower() == "a" for v in values):
            self.driver.page.keyboard.press("Control+A")
            return
        if Keys.CONTROL in values and any(str(v).lower() == "v" for v in values):
            self.driver.page.keyboard.press("Control+V")
            return
        if Keys.DELETE in values:
            self.driver.page.keyboard.press("Delete")
            return
        if Keys.ENTER in values:
            self.driver.page.keyboard.press("Enter")
            return
        if Keys.ESCAPE in values:
            self.driver.page.keyboard.press("Escape")
            return

        if tag in ("input", "textarea"):
            try:
                self.handle.fill(text, timeout=3000)
                return
            except Exception:
                pass

        if text:
            self.driver.page.keyboard.type(text, delay=0)

    def get_attribute(self, name):
        if name == "outerHTML":
            return self.driver._eval_on_handle(self.handle, "el => el.outerHTML")
        return self.handle.get_attribute(name)

    def content_frame(self):
        try:
            return self.handle.content_frame()
        except Exception:
            return None

    @property
    def text(self):
        try:
            return self.driver._eval_on_handle(self.handle, "el => el.innerText || el.textContent || ''")
        except Exception:
            return ""

    @property
    def tag_name(self):
        try:
            return (self.driver._eval_on_handle(self.handle, "el => el.tagName") or "").lower()
        except Exception:
            return ""

    @property
    def size(self):
        try:
            box = self.handle.bounding_box() or {}
            return {"width": box.get("width", 0), "height": box.get("height", 0)}
        except Exception:
            return {"width": 0, "height": 0}

    @property
    def location(self):
        try:
            box = self.handle.bounding_box() or {}
            return {"x": box.get("x", 0), "y": box.get("y", 0)}
        except Exception:
            return {"x": 0, "y": 0}

    def is_displayed(self):
        try:
            box = self.handle.bounding_box()
            return bool(box and box.get("width", 0) > 0 and box.get("height", 0) > 0)
        except Exception:
            return False

    def is_enabled(self):
        try:
            return not bool(self.get_attribute("disabled"))
        except Exception:
            return True


class PlaywrightDriver:
    def __init__(self, playwright, context, page):
        self._playwright = playwright
        self.context = context
        self.page = page
        self._frame = page.main_frame
        self._last_dialog = None
        self._accept_navigation_dialog = False
        self._pending_file_upload_path = None
        self._filechooser_upload_used = False
        self.switch_to = PlaywrightSwitchTo(self)
        self.page.on("dialog", self._on_dialog)
        self.page.on("filechooser", self._on_filechooser)

    def _on_dialog(self, dialog):
        text = getattr(dialog, "message", "") or ""
        self._last_dialog = None

        try:
            if self._accept_navigation_dialog:
                dialog.accept()
                print("페이지 이동 alert 자동 승인:", text.replace("\n", " ")[:100])
            elif ("작성 모드" in text and "변경" in text) or ("mode" in text.lower() and "change" in text.lower()):
                dialog.accept()
                print("모드 전환 alert 자동 승인:", text.replace("\n", " ")[:100])
            else:
                dialog.dismiss()
                print("Alert 자동 취소:", text.replace("\n", " ")[:100])
        except Exception:
            self._last_dialog = dialog

    def _on_filechooser(self, file_chooser):
        path = getattr(self, "_pending_file_upload_path", None)
        try:
            if path and os.path.exists(path):
                file_chooser.set_files(path)
                self._filechooser_upload_used = True
                print("파일 선택창 자동 처리:", os.path.basename(path))
            else:
                try:
                    file_chooser.set_files([])
                except Exception:
                    pass
                close_native_file_dialogs("filechooser_without_path")
        except Exception as e:
            print("파일 선택창 자동 처리 실패:", str(e)[:80])
            close_native_file_dialogs("filechooser_error")

    @property
    def current_url(self):
        return self.page.url

    @property
    def page_source(self):
        return self._active_frame().content()

    def get(self, url):
        self.switch_to.default_content()
        try:
            self.page.goto(url, wait_until="domcontentloaded", timeout=45000)
        except PlaywrightTimeoutError:
            pass

    def quit(self):
        try:
            self.context.close()
        finally:
            self._playwright.stop()

    def _active_frame(self):
        return self._frame or self.page.main_frame

    def _selector(self, by, value):
        if by == By.XPATH:
            return f"xpath={value}"
        if by == By.CSS_SELECTOR:
            return value
        if by == By.TAG_NAME:
            return value
        if by == By.ID:
            return f"#{value}"
        return value

    def find_elements(self, by, value):
        selector = self._selector(by, value)
        handles = self._active_frame().query_selector_all(selector)
        return [PlaywrightElement(self, h) for h in handles]

    def find_element(self, by, value):
        elems = self.find_elements(by, value)
        if not elems:
            raise Exception(f"element not found: {by}={value}")
        return elems[0]

    def _convert_arg(self, arg):
        if isinstance(arg, PlaywrightElement):
            return arg.handle
        if isinstance(arg, list):
            return [self._convert_arg(x) for x in arg]
        if isinstance(arg, tuple):
            return [self._convert_arg(x) for x in arg]
        if isinstance(arg, dict):
            return {k: self._convert_arg(v) for k, v in arg.items()}
        return arg

    def _eval_on_handle(self, handle, expression, arg=None):
        if arg is None:
            return handle.evaluate(expression)
        return handle.evaluate(expression, self._convert_arg(arg))

    def execute_script(self, script, *args):
        converted_args = [self._convert_arg(arg) for arg in args]
        wrapped = """
            ([script, args]) => {
                const body = 'return (function() {\\n' +
                    script +
                    '\\n}).apply(null, __args);';
                return Function('__args', body)(args);
            }
        """
        return self._active_frame().evaluate(wrapped, [script, converted_args])


class WebDriverWait:
    def __init__(self, driver, timeout):
        self.driver = driver
        self.timeout = timeout

    def until(self, condition):
        end_time = time.time() + self.timeout
        last_error = None
        while time.time() < end_time:
            try:
                result = condition(self.driver)
                if result:
                    return result
            except Exception as e:
                last_error = e
            time.sleep(0.1)
        raise last_error or TimeoutError("wait timeout")


class EC:
    @staticmethod
    def presence_of_element_located(locator):
        by, value = locator

        def _predicate(driver):
            return driver.find_element(by, value)

        return _predicate

    @staticmethod
    def element_to_be_clickable(locator):
        by, value = locator

        def _predicate(driver):
            elem = driver.find_element(by, value)
            return elem if elem.is_displayed() and elem.is_enabled() else False

        return _predicate


class ActionChains:
    def __init__(self, driver):
        self.driver = driver
        self._actions = []

    def key_down(self, key):
        self._actions.append(("down", key))
        return self

    def key_up(self, key):
        self._actions.append(("up", key))
        return self

    def send_keys(self, keys):
        self._actions.append(("type", keys))
        return self

    def perform(self):
        ctrl_down = False
        for action, value in self._actions:
            if action == "down" and value == Keys.CONTROL:
                self.driver.page.keyboard.down("Control")
                ctrl_down = True
            elif action == "up" and value == Keys.CONTROL:
                self.driver.page.keyboard.up("Control")
                ctrl_down = False
            elif action == "type":
                if value == Keys.DELETE:
                    self.driver.page.keyboard.press("Delete")
                elif value == Keys.ENTER:
                    self.driver.page.keyboard.press("Enter")
                elif value == Keys.ESCAPE:
                    self.driver.page.keyboard.press("Escape")
                elif ctrl_down and str(value).lower() in ("a", "v"):
                    self.driver.page.keyboard.press("Control+" + str(value).upper())
                else:
                    self.driver.page.keyboard.type(str(value), delay=0)
        if ctrl_down:
            self.driver.page.keyboard.up("Control")
        self._actions = []


# =========================================================
# 크롬 드라이버
# =========================================================

def find_local_chromedriver():
    """
    크롬 실행 속도 개선용.
    ChromeDriverManager().install()은 매번 버전 확인/네트워크 체크 때문에 느릴 수 있어
    로컬 chromedriver.exe를 먼저 찾는다.
    """
    candidates = []

    # 1) 환경변수
    env_path = os.environ.get("CHROMEDRIVER_PATH")
    if env_path:
        candidates.append(env_path)

    # 2) 현재 작업 폴더 / 스크립트 폴더 / tstory 폴더
    try:
        candidates.append(os.path.join(os.getcwd(), "chromedriver.exe"))
    except Exception:
        pass

    try:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        candidates.append(os.path.join(script_dir, "chromedriver.exe"))
    except Exception:
        pass

    candidates.extend([
        r"N:\개인\post\tstory\chromedriver.exe",
        r"C:\chromedriver\chromedriver.exe",
        r"C:\WebDriver\chromedriver.exe",
    ])

    # 3) PATH
    try:
        path_driver = shutil.which("chromedriver")
        if path_driver:
            candidates.append(path_driver)
    except Exception:
        pass

    # 4) webdriver-manager 캐시
    try:
        userprofile = os.environ.get("USERPROFILE", "")
        if userprofile:
            cache_pattern = os.path.join(
                userprofile,
                ".wdm",
                "drivers",
                "chromedriver",
                "**",
                "chromedriver.exe"
            )
            cached = glob.glob(cache_pattern, recursive=True)
            cached = [p for p in cached if os.path.exists(p)]
            cached.sort(key=lambda p: os.path.getmtime(p), reverse=True)
            candidates.extend(cached)
    except Exception:
        pass

    # 중복 제거 후 존재 확인
    seen = set()
    for p in candidates:
        if not p:
            continue

        p = os.path.abspath(p)

        if p in seen:
            continue

        seen.add(p)

        if os.path.exists(p) and os.path.isfile(p):
            return p

    return None


def kill_chrome_and_cleanup_profile():
    """
    Chrome 프로세스 강제 종료 + 프로필 잠금 파일 삭제.
    'Chrome instance exited' 오류 방지용.
    """
    import subprocess

    # 1) Chrome 프로세스 종료
    try:
        subprocess.run(
            ["taskkill", "/f", "/im", "chrome.exe"],
            capture_output=True, timeout=5
        )
        time.sleep(1)
        print("Chrome 프로세스 종료 완료")
    except Exception as e:
        print("Chrome 프로세스 종료 실패(무시):", str(e)[:60])

    # 2) 프로필 잠금 파일 삭제
    lock_files = [
        os.path.join(CHROME_PROFILE_DIR, "SingletonLock"),
        os.path.join(CHROME_PROFILE_DIR, "SingletonSocket"),
        os.path.join(CHROME_PROFILE_DIR, "SingletonCookie"),
    ]
    for f in lock_files:
        try:
            if os.path.exists(f):
                os.remove(f)
                print("잠금 파일 삭제:", f)
        except Exception as e:
            print("잠금 파일 삭제 실패(무시):", f, str(e)[:40])


def cleanup_chrome_runtime_cache():
    """Remove disposable Chrome caches while preserving login/session data."""
    profile_root = os.path.abspath(CHROME_PROFILE_DIR)
    cache_paths = [
        os.path.join(profile_root, "Default", "Cache"),
        os.path.join(profile_root, "Default", "Code Cache"),
        os.path.join(profile_root, "Default", "GPUCache"),
        os.path.join(profile_root, "Default", "DawnWebGPUCache"),
        os.path.join(profile_root, "Default", "DawnGraphiteCache"),
        os.path.join(profile_root, "GrShaderCache"),
        os.path.join(profile_root, "GraphiteDawnCache"),
        os.path.join(profile_root, "ShaderCache"),
    ]

    removed_bytes = 0
    for path in cache_paths:
        absolute = os.path.abspath(path)
        try:
            if os.path.commonpath([profile_root, absolute]) != profile_root:
                continue
            if not os.path.isdir(absolute):
                continue
            for root, _, files in os.walk(absolute):
                for name in files:
                    try:
                        removed_bytes += os.path.getsize(os.path.join(root, name))
                    except Exception:
                        pass
            shutil.rmtree(absolute, ignore_errors=True)
        except Exception:
            pass

    if removed_bytes:
        print(f"크롬 캐시 정리: {removed_bytes / (1024 * 1024):.1f}MB")


def create_driver():
    os.makedirs(CHROME_PROFILE_DIR, exist_ok=True)
    cleanup_chrome_runtime_cache()

    print("Playwright Chrome 실행 준비 중...")

    def _launch_playwright_driver():
        pw = sync_playwright().start()
        context = pw.chromium.launch_persistent_context(
            user_data_dir=CHROME_PROFILE_DIR,
            channel="chrome",
            headless=False,
            viewport=None,
            args=[
                "--profile-directory=Default",
                "--start-maximized",
                "--no-first-run",
                "--no-default-browser-check",
                "--disable-popup-blocking",
                "--disable-notifications",
                "--disable-blink-features=AutomationControlled",
            ],
        )
        page = context.pages[0] if context.pages else context.new_page()
        return PlaywrightDriver(pw, context, page)

    try:
        driver = _launch_playwright_driver()
        print("Playwright Chrome 실행 완료")
        return driver
    except Exception as e:
        msg = str(e)
        lowered_msg = msg.lower()
        if (
            "another process" in lowered_msg
            or "singleton" in lowered_msg
            or "process singleton" in lowered_msg
            or "target page, context or browser has been closed" in lowered_msg
            or "targetclosed" in lowered_msg
        ):
            print("Chrome 프로필 사용 중 - 프로세스/잠금 정리 후 재시도:", msg[:100])
            kill_chrome_and_cleanup_profile()
            driver = _launch_playwright_driver()
            print("Playwright Chrome 재시도 실행 완료")
            return driver
        raise Exception(
            f"Playwright Chrome 시작 실패: {msg[:160]}\n"
            "Chrome을 직접 실행해서 오류가 없는지 확인하거나 Chrome을 재설치해 주세요."
        ) from e

    options = webdriver.ChromeOptions()
    options.add_argument(f"--user-data-dir={CHROME_PROFILE_DIR}")
    options.add_argument("--profile-directory=Default")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--start-maximized")
    options.add_argument("--no-first-run")
    options.add_argument("--no-default-browser-check")
    options.add_argument("--disable-popup-blocking")
    options.add_argument("--disable-notifications")
    options.add_experimental_option("excludeSwitches", ["enable-logging", "enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)
    options.set_capability("unhandledPromptBehavior", "dismiss")

    # 페이지 전체 로딩 완료까지 기다리지 않고 DOM 준비 시점에 진행
    try:
        options.page_load_strategy = "eager"
    except Exception:
        pass

    print("크롬 실행 준비 중...")

    local_driver = find_local_chromedriver()

    # 첫 시도
    try:
        if local_driver:
            print("로컬 chromedriver 사용:", local_driver)
            return webdriver.Chrome(service=Service(local_driver), options=options)
        print("로컬 chromedriver 없음 - webdriver-manager로 확인합니다.")
        return webdriver.Chrome(
            service=Service(ChromeDriverManager().install()), options=options
        )
    except Exception as e:
        err = str(e)
        if "Chrome instance exited" in err or "session not created" in err:
            print("Chrome 실행 실패 - 프로세스/잠금 정리 후 재시도:", err[:80])
            kill_chrome_and_cleanup_profile()
        else:
            raise  # 다른 오류는 그대로 전파

    # 재시도: .wdm 캐시 삭제 후 현재 Chrome 버전에 맞는 드라이버 강제 재다운로드
    time.sleep(1)
    print("webdriver-manager 캐시 삭제 후 재다운로드 중...")
    try:
        import shutil
        wdm_cache = os.path.join(os.path.expanduser("~"), ".wdm")
        shutil.rmtree(wdm_cache, ignore_errors=True)
        print(".wdm 캐시 삭제 완료:", wdm_cache)
        new_driver_path = ChromeDriverManager().install()
        print("새 chromedriver 설치 완료:", new_driver_path)
        return webdriver.Chrome(service=Service(new_driver_path), options=options)
    except Exception as e2:
        if "Chrome instance exited" not in str(e2) and "session not created" not in str(e2):
            raise

    # 3차 시도: 프로필 폴더 초기화
    print("Chrome 프로필 손상 의심 - 프로필 백업 후 초기화...")
    try:
        import shutil
        backup_dir = CHROME_PROFILE_DIR + "_backup"
        if os.path.exists(backup_dir):
            shutil.rmtree(backup_dir, ignore_errors=True)
        if os.path.exists(CHROME_PROFILE_DIR):
            shutil.move(CHROME_PROFILE_DIR, backup_dir)
            print(f"기존 프로필 백업: {backup_dir}")
        os.makedirs(CHROME_PROFILE_DIR, exist_ok=True)
        # options에 이미 profile dir이 설정되어 있으므로 그대로 재사용
        local_driver2 = find_local_chromedriver()
        if local_driver2:
            return webdriver.Chrome(service=Service(local_driver2), options=options)
        return webdriver.Chrome(
            service=Service(ChromeDriverManager().install()), options=options
        )
    except Exception as e3:
        raise Exception(
            f"Chrome 시작 실패 (프로필 초기화 후에도 실패): {str(e3)[:120]}\n"
            "Chrome을 직접 실행해서 오류가 없는지 확인하거나 Chrome을 재설치해 주세요.\n"
            f"백업 프로필: {CHROME_PROFILE_DIR}_backup"
        ) from e3



def safe_dismiss_alert(driver):
    """
    티스토리 임시저장 alert 자동 취소.
    예: '저장된 글이 있습니다. 이어서 작성하시겠습니까?'
    """
    try:
        alert = driver.switch_to.alert
        text = alert.text
        print("Alert 감지 - 취소:", text.replace("\n", " ")[:80])
        alert.dismiss()
        time.sleep(0.05)
        return True
    except Exception:
        return False


def safe_accept_navigation_alert(driver):
    """Accept only an alert that is blocking an explicit page navigation."""
    try:
        alert = driver.switch_to.alert
        text = alert.text
        print("페이지 이동 Alert 감지 - 확인:", text.replace("\n", " ")[:80])
        alert.accept()
        time.sleep(0.05)
        return True
    except Exception:
        return False


def _set_navigation_dialog_mode(driver, enabled):
    try:
        driver._accept_navigation_dialog = bool(enabled)
    except Exception:
        pass


def safe_get(driver, url):
    """
    페이지 이동 전후 alert 처리.
    고속 버전:
    - 이미 같은 글쓰기 주소면 불필요한 get 생략 가능
    - 기본 대기 시간 단축
    """
    safe_dismiss_alert(driver)

    try:
        current = ""
        try:
            current = driver.current_url
        except Exception:
            pass

        # 이미 정확한 글쓰기 페이지이고 제목창이 있으면 이동 생략
        try:
            if current.startswith(url) and driver.execute_script(
                "return !!document.querySelector('#post-title-inp, textarea[placeholder*=\\\"제목\\\"]');"
            ):
                return
        except Exception:
            pass

        navigated = False
        last_nav_error = None
        for attempt in range(3):
            try:
                _set_navigation_dialog_mode(driver, True)
                try:
                    driver.get(url)
                finally:
                    _set_navigation_dialog_mode(driver, False)
                navigated = True
                break
            except Exception as nav_error:
                _set_navigation_dialog_mode(driver, False)
                last_nav_error = nav_error
                msg = str(nav_error)
                if "ERR_ABORTED" in msg or "net::ERR_ABORTED" in msg:
                    print("페이지 이동 ERR_ABORTED 재시도:", attempt + 1)
                    safe_accept_navigation_alert(driver)
                    time.sleep(0.8)
                    continue
                raise
        if not navigated:
            raise Exception(f"페이지 이동 3회 실패: {url}") from last_nav_error

    except Exception as e:
        msg = str(e)

        if "unexpected alert" in msg.lower() or "Alert Text" in msg:
            safe_accept_navigation_alert(driver)
            time.sleep(0.05)
            navigated = False
            last_nav_error = None
            for attempt in range(3):
                try:
                    _set_navigation_dialog_mode(driver, True)
                    try:
                        driver.get(url)
                    finally:
                        _set_navigation_dialog_mode(driver, False)
                    navigated = True
                    break
                except Exception as nav_error:
                    _set_navigation_dialog_mode(driver, False)
                    last_nav_error = nav_error
                    if "ERR_ABORTED" in str(nav_error):
                        print("alert 처리 후 페이지 이동 ERR_ABORTED 재시도:", attempt + 1)
                        safe_accept_navigation_alert(driver)
                        time.sleep(0.8)
                        continue
                    raise
            if not navigated:
                raise Exception(f"alert 처리 후 페이지 이동 3회 실패: {url}") from last_nav_error
        else:
            raise

    time.sleep(0.05)
    safe_dismiss_alert(driver)




def set_debug_dir_for_sheet(path1, path2_name):
    """
    디버그 폴더를 엑셀 B1 아래 debug로 설정.
    예:
    B1 = N:\\개인\\post\\tstory
    → N:\\개인\\post\\tstory\\debug

    B1 = tstory
    → tstory\\debug
    """
    global DEBUG_DIR

    try:
        base_path = str(path2_name).strip()
        DEBUG_DIR = os.path.join(base_path, "debug")
        os.makedirs(DEBUG_DIR, exist_ok=True)
    except Exception:
        DEBUG_DIR = os.path.join(os.getcwd(), "debug")
        os.makedirs(DEBUG_DIR, exist_ok=True)

    return DEBUG_DIR


def get_debug_path(filename):
    r"""
    디버깅 파일은 현재 시트의 B1\debug 폴더에 저장.
    """
    try:
        os.makedirs(DEBUG_DIR, exist_ok=True)
        return os.path.join(DEBUG_DIR, filename)
    except Exception:
        return os.path.join(os.getcwd(), filename)


def save_debug_text(filename, content):
    r"""Save debug output only in the current sheet's B1\debug folder."""
    saved_paths = []
    errors = []
    targets = [get_debug_path(filename)]

    for path in targets:
        try:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(path, "w", encoding="utf-8") as f:
                f.write(str(content or ""))
                f.flush()
                os.fsync(f.fileno())
            saved_paths.append(path)
        except Exception as e:
            errors.append(f"{path}: {e}")

    if saved_paths:
        print("디버그 실제 저장:", " / ".join(saved_paths))
    if errors:
        print("디버그 저장 실패:", " | ".join(errors)[:500])
    return saved_paths


# =========================================================
# 공통 유틸
# =========================================================

def safe_click(driver, xpath_list, timeout=WAIT_TIME):
    driver.switch_to.default_content()

    for xp in xpath_list:
        try:
            elem = WebDriverWait(driver, timeout).until(
                EC.element_to_be_clickable((By.XPATH, xp))
            )
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", elem)
            time.sleep(0.3)
            driver.execute_script("arguments[0].click();", elem)
            return True
        except Exception:
            pass

    return False


def safe_find(driver, xpath_list, timeout=WAIT_TIME):
    for xp in xpath_list:
        try:
            elem = WebDriverWait(driver, timeout).until(
                EC.presence_of_element_located((By.XPATH, xp))
            )
            return elem
        except Exception:
            pass

    return None


def click_by_text_js(driver, text_list):
    driver.switch_to.default_content()

    script = """
    const texts = arguments[0];
    const candidates = Array.from(document.querySelectorAll(
        'button, a, div[role="button"], span, label, li'
    ));

    for (const text of texts) {
        for (const el of candidates) {
            const t = (el.innerText || el.textContent || '').trim();
            if (t === text || t.includes(text)) {
                el.scrollIntoView({block:'center'});
                el.click();
                return text;
            }
        }
    }
    return '';
    """

    try:
        return bool(driver.execute_script(script, text_list))
    except Exception:
        return False


def backup_excel():
    """
    엑셀 백업.
    파일명은 월일만 사용:
    blog_0525.xlsx
    이미 있으면 blog_0525_2.xlsx, blog_0525_3.xlsx 식으로 저장.
    """
    if not os.path.exists(EXCEL_FILE):
        raise FileNotFoundError(f"엑셀 파일이 없습니다: {EXCEL_FILE}")

    os.makedirs(BACKUP_DIR, exist_ok=True)

    mmdd = datetime.now().strftime("%m%d")
    backup_file = os.path.join(BACKUP_DIR, f"blog_{mmdd}.xlsx")

    if os.path.exists(backup_file):
        idx = 2

        while True:
            candidate = os.path.join(BACKUP_DIR, f"blog_{mmdd}_{idx}.xlsx")

            if not os.path.exists(candidate):
                backup_file = candidate
                break

            idx += 1

    shutil.copy2(EXCEL_FILE, backup_file)
    print("엑셀 백업 완료:", backup_file)



def repair_excel_remove_tables(src_file, repaired_file=None):
    """
    openpyxl이 'Table with name 표3 already exists' 같은 오류로
    엑셀을 열지 못할 때, xlsx 내부의 Excel Table 정의만 제거한 복구본을 만든다.

    자동화에는 엑셀의 '표 기능'이 필요 없고 셀 값만 필요하므로,
    xl/tables/* 와 worksheet의 tableParts를 제거해서 openpyxl 로딩 오류를 피한다.
    """
    if repaired_file is None:
        base, ext = os.path.splitext(src_file)
        repaired_file = base + "_repaired" + ext

    tableparts_re = re.compile(
        rb'<tableParts\b[^>]*>.*?</tableParts>',
        flags=re.DOTALL
    )

    with zipfile.ZipFile(src_file, "r") as zin:
        with zipfile.ZipFile(repaired_file, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                name = item.filename

                # Excel table 정의 파일 제거
                if name.startswith("xl/tables/") and name.endswith(".xml"):
                    continue

                # worksheet rels 안의 table 관계 제거
                if name.startswith("xl/worksheets/_rels/") and name.endswith(".rels"):
                    data = zin.read(name)
                    data = re.sub(
                        rb'<Relationship[^>]+Type="[^"]*/table"[^>]*/>',
                        b'',
                        data
                    )
                    data = re.sub(
                        rb"<Relationship[^>]+Type='[^']*/table'[^>]*/>",
                        b'',
                        data
                    )
                    zout.writestr(item, data)
                    continue

                # worksheet xml 안의 tableParts 제거
                if name.startswith("xl/worksheets/") and name.endswith(".xml"):
                    data = zin.read(name)
                    data = tableparts_re.sub(b"", data)
                    zout.writestr(item, data)
                    continue

                # content types 안의 table override 제거
                if name == "[Content_Types].xml":
                    data = zin.read(name)
                    data = re.sub(
                        rb'<Override[^>]+PartName="/xl/tables/[^"]+"[^>]*/>',
                        b'',
                        data
                    )
                    data = re.sub(
                        rb"<Override[^>]+PartName='/xl/tables/[^']+'[^>]*/>",
                        b'',
                        data
                    )
                    zout.writestr(item, data)
                    continue

                zout.writestr(item, zin.read(name))

    return repaired_file


def load_workbook_resilient(excel_file):
    """
    엑셀 로드 안전 버전.
    일반 로드 실패 시, Excel Table 정의를 제거한 복구본을 만들어 다시 로드한다.
    """
    # On mapped/network drives an opened Excel workbook can surface as
    # BadZipFile or WinError 5 instead of PermissionError. Test readability
    # first so the user gets the correct action instead of a corruption error.
    try:
        with open(excel_file, "rb") as f:
            signature = f.read(4)
        if signature != b"PK\x03\x04":
            raise Exception(
                f"엑셀 파일 형식이 올바르지 않습니다: {excel_file} "
                f"(파일 시작값={signature!r})"
            )
    except PermissionError as e:
        raise Exception(
            f"엑셀 파일이 열려 있거나 다른 프로그램이 사용 중입니다. "
            f"Excel을 완전히 닫은 뒤 다시 실행하세요: {excel_file}"
        ) from e
    except OSError as e:
        if getattr(e, "errno", None) in (9, 13) or getattr(e, "winerror", None) in (5, 32, 33):
            raise Exception(
                f"엑셀 파일을 읽을 수 없습니다. Excel을 완전히 닫고 "
                f"N: 드라이브 연결을 확인하세요: {excel_file} / {e}"
            ) from e
        raise

    try:
        return openpyxl.load_workbook(excel_file)
    except (zipfile.BadZipFile, OSError) as e:
        raise Exception(
            f"엑셀 파일 읽기 실패입니다. Excel이 열려 있으면 완전히 닫고 다시 실행하세요. "
            f"계속 실패하면 백업본으로 복구가 필요합니다: {excel_file} / {e}"
        ) from e
    except ValueError as e:
        msg = str(e)

        if "Table with name" not in msg and "Unable to read workbook" not in msg:
            raise

        print("엑셀 표 중복/손상 감지 - table 정의 제거 복구 시도")
        repaired_file = excel_file.replace(".xlsx", "_repaired.xlsx")
        repair_excel_remove_tables(excel_file, repaired_file)

        print("엑셀 복구본 생성:", repaired_file)
        print("복구본으로 다시 로드합니다.")

        return openpyxl.load_workbook(repaired_file)


def _save_workbook_atomic(wb, target_file):
    """
    Save to a local temporary file first, validate it, copy it beside the
    target, then atomically replace the target. Ctrl+C before os.replace()
    leaves the existing workbook untouched.
    """
    target_file = os.path.abspath(target_file)
    target_dir = os.path.dirname(target_file)
    os.makedirs(target_dir, exist_ok=True)

    token = uuid.uuid4().hex
    local_temp = os.path.join(tempfile.gettempdir(), f"tstory_excel_{token}.xlsx")
    # MYBOX rejects filenames beginning with ".~", so use a normal visible
    # temporary filename in the target directory.
    remote_temp = os.path.join(target_dir, f"tstory_excel_pending_{token}.xlsx")

    try:
        wb.save(local_temp)
        if not zipfile.is_zipfile(local_temp):
            raise Exception("로컬 임시 엑셀 ZIP 검증 실패")

        shutil.copyfile(local_temp, remote_temp)
        if not zipfile.is_zipfile(remote_temp):
            raise Exception("MYBOX 임시 엑셀 ZIP 검증 실패")

        os.replace(remote_temp, target_file)
        return target_file
    finally:
        for temp_path in (local_temp, remote_temp):
            try:
                if os.path.exists(temp_path):
                    os.remove(temp_path)
            except Exception:
                pass


def save_workbook_safe(wb):
    for attempt in range(1, 6):
        try:
            _save_workbook_atomic(wb, EXCEL_FILE)
            return EXCEL_FILE
        except KeyboardInterrupt:
            print("Ctrl+C 감지 - 임시 저장을 취소했습니다. 기존 blog.xlsx는 유지됩니다.")
            raise
        except PermissionError as e:
            print("=" * 70)
            print("엑셀 저장 경로가 잠겨 있거나 MYBOX가 파일 교체를 처리 중입니다.")
            print("Excel이 열려 있다면 닫고, 열려 있지 않다면 MYBOX 동기화를 잠시 기다려 주세요.")
            print("저장 대상:", EXCEL_FILE)
            print("상세:", str(e)[:160])
            print(f"닫으면 자동으로 다시 시도합니다. ({attempt}/5)")
            print("=" * 70)
            time.sleep(5)
        except Exception as e:
            print("엑셀 저장 재시도:", e)
            time.sleep(3)

    result_file = EXCEL_FILE.replace(".xlsx", "_result.xlsx")
    try:
        _save_workbook_atomic(wb, result_file)
        print("원본 엑셀 저장 실패로 결과 파일에 저장:", result_file)
        print("다음 실행 전 blog.xlsx를 닫고 result 파일 내용을 확인하세요.")
        return result_file
    except PermissionError:
        print("=" * 70)
        print("결과 파일도 저장할 수 없습니다. 엑셀 또는 동기화 프로그램 잠금을 확인하세요.")
        print("파일을 닫은 뒤 다시 실행해 주세요:", EXCEL_FILE)
        print("=" * 70)
        raise


def wait_page_ready(driver, timeout=4):
    end_time = time.time() + timeout

    while time.time() < end_time:
        try:
            if driver.execute_script("return document.readyState") in ("complete", "interactive"):
                return True
        except Exception:
            pass

        time.sleep(0.05)

    return False


# =========================================================
# HTML 파싱 / 대표 이미지 추출
# =========================================================

def extract_tags_from_html(html):
    """
    HTML 하단의 태그 문구에서 태그 추출
    예:
    복사용 태그 (쉼표 구분, 한 줄):
    라식, 라섹, 스마일라식 ...
    """
    soup = BeautifulSoup(html, "lxml")
    text = soup.get_text("\n")

    patterns = [
        r"복사용\s*태그[^\n]*\n(.+)",
        r"태그\s*\([^\n]*쉼표[^\n]*\)\s*[:：]?\s*\n(.+)",
        r"태그\s*[:：]\s*(.+)"
    ]

    for pat in patterns:
        m = re.search(pat, text, re.IGNORECASE)

        if m:
            line = m.group(1).strip()

            # 너무 길게 다음 본문까지 잡히는 것 방지
            line = line.split("\n")[0].strip()

            # 앞뒤 불필요 문구 제거
            line = line.replace("복사하기", "").strip()

            tags = [t.strip().lstrip("#").strip() for t in line.split(",") if t.strip()]

            # 티스토리 태그 입력용: 쉼표 구분 한 줄
            if tags:
                return ", ".join(tags)

    # HTML 주석/원문에서 직접 찾기
    m = re.search(r"복사용\s*태그[^\n\r]*[\n\r]+(.+)", html, re.IGNORECASE)

    if m:
        line = re.sub(r"<[^>]+>", " ", m.group(1))
        line = BeautifulSoup(line, "lxml").get_text(" ").strip()
        tags = [t.strip().lstrip("#").strip() for t in line.split(",") if t.strip()]

        if tags:
            return ", ".join(tags)

    return ""



def extract_copy_tags_from_html_text(html_text):
    """
    HTML 본문 안의 '복사용 태그' 섹션에서 태그만 추출.
    예:
    복사용 태그 (쉼표 구분, 한 줄):
    라식, 라섹, 스마일라식 ...
    """
    if not html_text:
        return ""

    text = str(html_text)

    patterns = [
        r"복사용\s*태그\s*\([^)]*\)\s*[:：]\s*([\s\S]*?)(?:</body>|</html>|$)",
        r"복사용\s*태그\s*[:：]\s*([\s\S]*?)(?:</body>|</html>|$)",
    ]

    for pat in patterns:
        m = re.search(pat, text, flags=re.IGNORECASE)

        if not m:
            continue

        block = m.group(1)

        # HTML 태그 제거
        block = re.sub(r"<br\s*/?>", "\n", block, flags=re.IGNORECASE)
        block = re.sub(r"</p\s*>", "\n", block, flags=re.IGNORECASE)
        block = re.sub(r"<[^>]+>", " ", block)

        # 너무 긴 설명/공백 정리
        block = re.sub(r"&nbsp;", " ", block)
        block = re.sub(r"\s+", " ", block).strip()

        # 다음 섹션성 문구가 있으면 그 앞까지만
        stop_words = [
            "복사하기",
            "마무리",
            "정리",
            "본문 끝",
            "끝",
        ]

        for sw in stop_words:
            idx = block.find(sw)
            if idx > 0:
                block = block[:idx].strip()

        # 쉼표가 있는 태그 줄만 사용
        if "," in block:
            return block

    return ""


def remove_copy_tags_section_from_html(html_text):
    """
    실제 티스토리 본문에 들어가지 않도록
    HTML 하단의 '복사용 태그' 섹션을 제거.
    """
    if not html_text:
        return html_text

    text = str(html_text)

    # </body> 앞에 있는 복사용 태그 섹션 제거
    patterns = [
        r"\s*<[^>]*>\s*복사용\s*태그\s*\([^)]*\)\s*[:：][\s\S]*?(?=</body>|</html>|$)",
        r"\s*복사용\s*태그\s*\([^)]*\)\s*[:：][\s\S]*?(?=</body>|</html>|$)",
        r"\s*<[^>]*>\s*복사용\s*태그\s*[:：][\s\S]*?(?=</body>|</html>|$)",
        r"\s*복사용\s*태그\s*[:：][\s\S]*?(?=</body>|</html>|$)",
    ]

    for pat in patterns:
        text = re.sub(pat, "", text, flags=re.IGNORECASE)

    return text



def remove_bottom_12_tags_from_html_text(html_text):
    """
    HTML 제일 밑에 '태그:'가 나오면 그 지점부터 끝까지 본문에서 제거.
    복잡한 태그 개수 판단 없이, 사용자가 지정한 규칙만 적용.

    예:
    ...본문...
    태그:
    건강, 정책, 복지, 지원금 ...

    → '태그:'부터 제거
    """
    if not html_text:
        return html_text

    text = str(html_text)

    # </body> 또는 </html> 앞쪽만 대상으로 제거
    closing_match = re.search(r"(</body>|</html>)", text, flags=re.IGNORECASE)

    if closing_match:
        body_part = text[:closing_match.start()]
        closing_part = text[closing_match.start():]
    else:
        body_part = text
        closing_part = ""

    # 하단에 붙은 실제 태그 목록만 제거한다.
    # 본문 중간의 "태그:" 설명을 발견했다고 문서 끝까지 자르면 안 된다.
    tail_len = 5000
    cut = max(0, len(body_part) - tail_len)
    head = body_part[:cut]
    tail = body_part[cut:]

    marker_pattern = re.compile(
        r"(?:<(?P<tag>p|div)[^>]*>\s*)?태그\s*[:：]",
        flags=re.IGNORECASE,
    )
    matches = list(marker_pattern.finditer(tail))
    for m in reversed(matches):
        suffix = tail[m.end():]
        if _is_bottom_tag_list_plain(suffix):
            print("본문 하단 태그 영역 제거: 태그: 이후")
            return head + tail[:m.start()] + closing_part

    return text



def _is_bottom_tag_list_plain(text):
    plain = re.sub(r"<br\s*/?>", "\n", str(text or ""), flags=re.IGNORECASE)
    plain = re.sub(r"<[^>]+>", " ", plain)
    plain = html_lib.unescape(plain)
    plain = re.sub(r"\s+", " ", plain).strip()
    if not plain or "," not in plain:
        return False

    parts = [p.strip().strip("#") for p in plain.split(",") if p.strip()]
    if len(parts) < 6 or len(parts) > 30:
        return False

    short_count = 0
    for part in parts:
        if not part or len(part) > 35:
            return False
        if re.search(r"https?://|\[|\]|\(|\)|</?|출처\s*:", part, flags=re.IGNORECASE):
            return False
        short_count += 1

    return short_count >= 6


def remove_bottom_plain_tag_list_from_html_text(html_text):
    """Remove a bare comma-separated tag list left at the very bottom of body HTML."""
    if not html_text:
        return html_text

    text = str(html_text)
    closing_match = re.search(r"(</body>|</html>)", text, flags=re.IGNORECASE)
    if closing_match:
        body_part = text[:closing_match.start()]
        closing_part = text[closing_match.start():]
    else:
        body_part = text
        closing_part = ""

    # Remove repeated final <p>/<div> blocks when they are just comma tags.
    changed = False
    for _ in range(3):
        m = re.search(r"\s*<(?P<tag>p|div)[^>]*>(?P<inner>[\s\S]{0,1600}?)</(?P=tag)>\s*$", body_part, flags=re.IGNORECASE)
        if not m or not _is_bottom_tag_list_plain(m.group("inner")):
            break
        body_part = body_part[:m.start()]
        changed = True

    # Also handle plain text tag lines at EOF.
    m = re.search(r"(?P<line>[^\n<]{0,1600}(?:,\s*[^\n<]{1,80}){5,})\s*$", body_part)
    if m and _is_bottom_tag_list_plain(m.group("line")):
        body_part = body_part[:m.start()]
        changed = True

    if changed:
        print("본문 하단 쉼표 태그 줄 제거")
        return body_part + closing_part

    return text


def remove_html_tag_area_blocks(html_text):
    """Remove generated visual tag-area blocks from article body before posting."""
    if not html_text:
        return html_text

    text = str(html_text)
    if not re.search(r'class\s*=\s*["\'][^"\']*\btag-area\b', text, flags=re.IGNORECASE):
        return text

    try:
        soup = BeautifulSoup(text, "lxml")
        removed = 0
        for node in soup.select(".tag-area"):
            node.decompose()
            removed += 1

        if removed > 0:
            print(f"본문 tag-area 태그 블록 제거: {removed}개")
            return str(soup)
    except Exception as e:
        print("본문 tag-area 태그 블록 제거 실패:", str(e)[:120])

    return text


def remove_duplicate_tag_plain_from_html(html_text):
    """Keep the visual tag-area, but remove its duplicate plain '태그:' line."""
    if not html_text:
        return html_text

    text = str(html_text)
    if not re.search(r'class\s*=\s*["\'][^"\']*\btag-plain\b', text, flags=re.IGNORECASE):
        return text

    try:
        soup = BeautifulSoup(text, "lxml")
        removed = 0
        for node in soup.select(".tag-plain"):
            node.decompose()
            removed += 1
        if removed:
            print(f"본문 중복 두 번째 태그 줄 제거: {removed}개")
            return str(soup)
    except Exception as e:
        print("본문 중복 두 번째 태그 줄 제거 실패:", str(e)[:120])

    return text


def remove_tistory_source_attribution_from_html_text(html_text):
    """Remove Tistory copy-source attribution when it was accidentally pasted into source HTML."""
    if not html_text:
        return html_text

    text = str(html_text)
    new_text = text

    # 완결된 한 개의 p/div 블록만 검사해 제거한다. [\s\S]로 다음 블록까지
    # 삼키면 출처 문구 뒤의 정상 본문이 함께 잘릴 수 있다.
    block_pattern = re.compile(
        r"\s*<(?P<tag>p|div)\b[^>]*>(?P<inner>[\s\S]*?)</(?P=tag)>",
        flags=re.IGNORECASE,
    )

    def remove_source_block(match):
        inner = match.group("inner")
        plain = BeautifulSoup(inner, "lxml").get_text(" ")
        plain = html_lib.unescape(re.sub(r"\s+", " ", plain)).strip()
        if (
            re.match(r"^출처\s*:", plain, flags=re.IGNORECASE)
            and re.search(r"https?://", plain, flags=re.IGNORECASE)
            and re.search(r"tistory|티스토리", plain, flags=re.IGNORECASE)
        ):
            return ""
        return match.group(0)

    new_text = block_pattern.sub(remove_source_block, new_text)
    new_text = re.sub(
        r"(?m)^[ \t]*출처\s*:\s*\[[^\]\r\n]+\]\(https?://[^)\r\n]+\)"
        r"[ \t]*(?:\[[^\]\r\n]*티스토리[^\]\r\n]*\])?[ \t]*\r?\n?",
        "",
        new_text,
        flags=re.IGNORECASE,
    )

    if new_text != text:
        print("본문 출처 문구 제거")
    return new_text


def extract_and_save_body_base64_images(html_text, title):
    """
    HTML 본문 안 data:image/base64 이미지를 D:/thumb/body에 저장하고,
    치환용 item 목록을 반환한다.
    """
    if not html_text:
        return []

    text = str(html_text)
    os.makedirs(BODY_IMAGE_DIR, exist_ok=True)

    safe_title = sanitize_filename(title)
    items = []

    pattern = re.compile(
        r"(<img\b[^>]*?\bsrc\s*=\s*[\"'])(data:image/([a-zA-Z0-9+.-]+);base64,([^\"']+))([\"'][^>]*>)",
        flags=re.IGNORECASE | re.DOTALL
    )

    for m in pattern.finditer(text):
        full_data_src = m.group(2)
        ext = (m.group(3) or "png").lower()
        b64 = m.group(4)

        if ext in ("jpeg", "jpg"):
            file_ext = "jpg"
        elif ext == "webp":
            file_ext = "webp"
        elif ext == "gif":
            file_ext = "gif"
        else:
            file_ext = "png"

        idx = len(items) + 1
        filename = f"{safe_title}_{idx}.{file_ext}"
        out_path = os.path.join(BODY_IMAGE_DIR, filename)

        try:
            clean_b64 = re.sub(r"\s+", "", b64)
            data = base64.b64decode(clean_b64)

            if not os.path.exists(out_path) or os.path.getsize(out_path) == 0:
                with open(out_path, "wb") as f:
                    f.write(data)

            items.append({
                "data_src": full_data_src,
                "path": out_path,
                "filename": filename,
                "url": ""
            })

        except Exception as e:
            print("본문 base64 이미지 저장 실패:", str(e)[:120])

    if items:
        print(f"본문 base64 이미지 저장 완료: {len(items)}개 → {BODY_IMAGE_DIR}")

    return items


def get_editor_uploaded_image_urls(driver):
    """
    현재 에디터/페이지 안에서 티스토리 업로드 이미지 URL 후보를 수집한다.
    """
    driver.switch_to.default_content()

    urls = []

    try:
        urls = driver.execute_script("""
            const urls = [];

            function addFromDoc(doc) {
                try {
                    const imgs = Array.from(doc.querySelectorAll('img'));
                    for (const img of imgs) {
                        const src = img.src || img.getAttribute('src') || '';
                        if (!src) continue;
                        if (src.startsWith('data:')) continue;
                        if (src.startsWith('blob:')) continue;
                        if (src.includes('kakaocdn') || src.includes('daumcdn') || src.includes('tistory')) {
                            // 에디터 내장 UI/아이콘 이미지 제외 (keditor, photos-web, dist 경로)
                            if (src.includes('keditor') || src.includes('photos-web') || src.includes('/dist/')) continue;
                            urls.push(src);
                        }
                    }
                } catch(e) {}
            }

            addFromDoc(document);

            for (const fr of Array.from(document.querySelectorAll('iframe'))) {
                try {
                    if (fr.contentDocument) addFromDoc(fr.contentDocument);
                } catch(e) {}
            }

            return Array.from(new Set(urls));
        """) or []
    except Exception:
        urls = []

    return urls



def find_editor_image_file_inputs(driver, prefer_existing=True):
    """
    티스토리 글쓰기 에디터의 본문 이미지 업로드 input[type=file] 찾기.

    v5 핵심 수정:
    - 기존 input[type=file]을 절대 삭제하지 않는다.
      티스토리는 숨은 file input을 미리 만들어두는 경우가 있어서 삭제하면
      첨부 → 사진을 눌러도 input이 다시 안 생길 수 있다.
    - 먼저 현재 DOM의 숨은 file input을 그대로 사용한다.
    - 없을 때만 첨부 버튼을 열고, 사진/이미지 메뉴를 클릭한다.
    - 메뉴 텍스트를 못 찾으면 첨부 버튼 아래 좌표 클릭으로 1번째 메뉴를 누른다.
    """
    driver.switch_to.default_content()

    def usable_file_inputs_current_context():
        try:
            inputs = driver.find_elements(By.XPATH, '//input[@type="file"]')
        except Exception:
            inputs = []

        scored = []
        for inp in inputs:
            try:
                accept = (inp.get_attribute("accept") or "").lower()
                name = (inp.get_attribute("name") or "").lower()
                iid = (inp.get_attribute("id") or "").lower()
                cls = (inp.get_attribute("class") or "").lower()
                outer = (inp.get_attribute("outerHTML") or "").lower()[:600]
                joined = " ".join([accept, name, iid, cls, outer])

                score = 50
                if "image" in joined or "jpg" in joined or "jpeg" in joined or "png" in joined or "gif" in joined or "webp" in joined:
                    score = 0
                elif accept == "" or "file" in joined:
                    score = 10

                # 동영상/오디오 전용 input은 후순위
                if "video" in joined or "audio" in joined:
                    score += 100

                scored.append((score, inp))
            except Exception:
                scored.append((50, inp))

        scored.sort(key=lambda x: x[0])
        return [inp for _, inp in scored]

    def click_attach_button():
        """첨부 버튼 클릭. 클릭한 버튼 좌표도 같이 반환."""
        try:
            result = driver.execute_script("""
                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }

                const nodes = Array.from(document.querySelectorAll('button,a,span,div[role="button"],label'));
                let candidates = [];

                for (const el of nodes) {
                    if (!visible(el)) continue;

                    const r = el.getBoundingClientRect();
                    const t = (el.innerText || el.textContent || '').trim();
                    const aria = (el.getAttribute('aria-label') || '').trim();
                    const title = (el.getAttribute('title') || '').trim();
                    const cls = (el.className || '').toString().toLowerCase();
                    const id = (el.id || '').toLowerCase();
                    const joined = (t + ' ' + aria + ' ' + title + ' ' + cls + ' ' + id).toLowerCase();

                    if (r.width > 320 || r.height > 150) continue;
                    if (joined.includes('image-edit') || joined.includes('img-edit') || joined.includes('photo-edit')) continue;
                    if (t.includes('편집') || t.includes('삭제') || t.includes('크기') || t.includes('정렬')) continue;

                    let score = 999;
                    if (t === '첨부' || aria === '첨부' || title === '첨부') score = 0;
                    else if (t.includes('첨부') || aria.includes('첨부') || title.includes('첨부')) score = 1;
                    else if (t === '사진' || aria.includes('사진') || title.includes('사진')) score = 5;
                    else if (t === '이미지' || aria.includes('이미지') || title.includes('이미지')) score = 6;

                    if (score < 999) {
                        candidates.push({el, text:t || aria || title || cls || id, score, x:r.x, y:r.y, w:r.width, h:r.height, area:r.width*r.height});
                    }
                }

                candidates.sort((a,b) => a.score - b.score || a.area - b.area || a.y - b.y);
                for (const item of candidates) {
                    try {
                        item.el.scrollIntoView({block:'center'});
                        item.el.click();
                        return {ok:true, text:item.text, x:item.x, y:item.y, w:item.w, h:item.h};
                    } catch(e) {}
                }
                return {ok:false};
            """)
            if result and result.get("ok"):
                print("본문 이미지 첨부 버튼 클릭:", str(result.get("text", "")).replace("\n", " ")[:80])
                time.sleep(0.35)
                close_native_file_dialogs("after_attach_click")
                return result
        except Exception as e:
            print("첨부 버튼 클릭 예외:", str(e)[:80])
        return None

    def click_photo_menu(attach_rect=None):
        """첨부 메뉴가 열린 뒤 사진/이미지 항목 클릭."""
        try:
            result = driver.execute_script("""
                const attach = arguments[0] || null;
                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }
                function nearAttach(r) {
                    if (!attach || typeof attach.x !== 'number') return true;
                    const ax = attach.x + attach.w / 2;
                    const ay = attach.y + attach.h;
                    return Math.abs((r.x + r.width / 2) - ax) < 260 && r.y >= ay - 20 && r.y <= ay + 420;
                }

                const nodes = Array.from(document.querySelectorAll(
                    'button,a,li,span,div[role="button"],div[role="menuitem"],.mce-menu-item,[class*="menu"],[class*="dropdown"] *'
                ));
                let candidates = [];

                for (const el of nodes) {
                    if (!visible(el)) continue;
                    const r = el.getBoundingClientRect();
                    const t = (el.innerText || el.textContent || '').trim();
                    const aria = (el.getAttribute('aria-label') || '').trim();
                    const title = (el.getAttribute('title') || '').trim();
                    const cls = (el.className || '').toString().toLowerCase();
                    const id = (el.id || '').toLowerCase();
                    const joined = (t + ' ' + aria + ' ' + title + ' ' + cls + ' ' + id).toLowerCase();

                    if (r.width > 520 || r.height > 180) continue;
                    if (joined.includes('동영상') || joined.includes('video') || joined.includes('지도') || joined.includes('이모티콘')) continue;
                    if (joined.includes('편집') || joined.includes('삭제') || joined.includes('정렬') || joined.includes('크기')) continue;
                    if (!nearAttach(r)) continue;

                    let score = 999;
                    if (t === '사진') score = 0;
                    else if (aria === '사진' || title === '사진') score = 1;
                    else if (t.includes('사진') || aria.includes('사진') || title.includes('사진')) score = 2;
                    else if (t === '이미지') score = 3;
                    else if (t.includes('이미지') || aria.includes('이미지') || title.includes('이미지')) score = 4;
                    else if (joined.includes('image') || joined.includes('photo') || joined.includes('picture')) score = 5;

                    if (score < 999) {
                        candidates.push({el, text:t || aria || title || cls || id, score, x:r.x, y:r.y, area:r.width*r.height});
                    }
                }

                candidates.sort((a,b) => a.score - b.score || a.area - b.area || a.y - b.y);
                for (const item of candidates) {
                    try {
                        item.el.scrollIntoView({block:'center'});
                        item.el.click();
                        return item.text + ' @ ' + Math.round(item.x) + ',' + Math.round(item.y);
                    } catch(e) {}
                }
                return '';
            """, attach_rect)
            if result:
                print("본문 이미지 사진 메뉴 클릭:", str(result).replace("\n", " ")[:100])
                time.sleep(0.5)
                close_native_file_dialogs("after_photo_menu_click")
                return True
        except Exception as e:
            print("사진 메뉴 클릭 예외:", str(e)[:80])
        return False

    def click_first_dropdown_item_by_coordinate(attach_rect=None):
        """텍스트 없는 사진 메뉴 대응: 첨부 버튼 아래 첫 번째 메뉴 좌표 클릭."""
        if not attach_rect:
            return False
        try:
            clicked = driver.execute_script("""
                const a = arguments[0];
                const points = [
                    [a.x + Math.max(35, a.w / 2), a.y + a.h + 22],
                    [a.x + Math.max(35, a.w / 2), a.y + a.h + 42],
                    [a.x + Math.max(35, a.w / 2), a.y + a.h + 62],
                    [a.x + 80, a.y + a.h + 42]
                ];
                for (const p of points) {
                    const el = document.elementFromPoint(Math.round(p[0]), Math.round(p[1]));
                    if (!el) continue;
                    const text = (el.innerText || el.textContent || el.getAttribute('aria-label') || el.getAttribute('title') || el.className || el.tagName).toString();
                    try {
                        el.click();
                        return text + ' @ ' + Math.round(p[0]) + ',' + Math.round(p[1]);
                    } catch(e) {}
                }
                return '';
            """, attach_rect)
            if clicked:
                print("본문 이미지 메뉴 좌표 클릭:", str(clicked).replace("\n", " ")[:100])
                time.sleep(0.6)
                close_native_file_dialogs("after_photo_coordinate_click")
                return True
        except Exception:
            pass
        return False

    # 0차: 이미 존재하는 숨은 input이 있으면 삭제하지 말고 바로 사용
    # 단, 본문 이미지 여러 장을 순서대로 넣을 때는 이전 업로드 input을 재사용하면
    # 티스토리 커서/선택 위치가 깨질 수 있으므로 prefer_existing=False로 새 메뉴를 열게 한다.
    if prefer_existing:
        inputs = usable_file_inputs_current_context()
        if inputs:
            print("기존 이미지 file input 사용:", len(inputs), "개")
            return inputs

    # 1차: 첨부 버튼 → 사진 메뉴
    attach_rect = click_attach_button()

    # 중요(v5): prefer_existing=False일 때는 여기서 기존 input을 바로 반환하지 않는다.
    # 티스토리는 첫 업로드 후 같은 input이 DOM에 남아 있는데,
    # 그 input을 재사용하면 두 번째 이미지의 change/upload 이벤트가 무시되거나
    # 커서 위치가 풀려서 이미지가 글 끝으로 밀릴 수 있다.
    # 따라서 매 이미지마다 반드시 사진 메뉴를 한 번 더 클릭한 뒤 input을 사용한다.
    if prefer_existing:
        inputs = usable_file_inputs_current_context()
        if inputs:
            return inputs

    if click_photo_menu(attach_rect):
        inputs = usable_file_inputs_current_context()
        if inputs:
            return inputs

    # 2차: 메뉴 텍스트가 없는 경우 좌표 클릭
    if click_first_dropdown_item_by_coordinate(attach_rect):
        inputs = usable_file_inputs_current_context()
        if inputs:
            return inputs

    # 3차: 첨부 메뉴가 닫혔을 수 있으니 한 번 더
    attach_rect = click_attach_button()
    if click_photo_menu(attach_rect):
        inputs = usable_file_inputs_current_context()
        if inputs:
            return inputs

    if click_first_dropdown_item_by_coordinate(attach_rect):
        inputs = usable_file_inputs_current_context()
        if inputs:
            return inputs

    # 4차: 최종 fallback
    # prefer_existing=False에서는 사진 메뉴를 못 연 상태의 오래된 input을 쓰지 않는다.
    # 오래된 input 재사용이 두 번째 이미지 실패의 핵심 원인이므로, 여기서는 빈 리스트를 반환해
    # 상위 로직이 명확히 실패/디버그 저장하도록 한다.
    if not prefer_existing:
        print("새 사진 메뉴 input 생성 실패 - 기존 input 재사용 안 함")
        return []

    inputs = usable_file_inputs_current_context()
    return inputs


def make_file_input_sendable(driver, inp):
    """현재 프레임 안의 file input을 Selenium send_keys 가능하게 보이도록 만든다."""
    try:
        driver.execute_script("""
            const el = arguments[0];
            el.removeAttribute('hidden');
            el.removeAttribute('disabled');
            el.style.display = 'block';
            el.style.visibility = 'visible';
            el.style.opacity = 1;
            el.style.width = '2px';
            el.style.height = '2px';
            el.style.position = 'fixed';
            el.style.left = '10px';
            el.style.top = '10px';
            el.style.zIndex = 999999;
        """, inp)
    except Exception:
        pass


def sort_file_inputs_for_image(inputs):
    scored = []
    for inp in inputs:
        try:
            accept = (inp.get_attribute("accept") or "").lower()
            name = (inp.get_attribute("name") or "").lower()
            iid = (inp.get_attribute("id") or "").lower()
            cls = (inp.get_attribute("class") or "").lower()
            outer = (inp.get_attribute("outerHTML") or "").lower()[:600]
            joined = " ".join([accept, name, iid, cls, outer])
            score = 50
            if "image" in joined or "jpg" in joined or "jpeg" in joined or "png" in joined or "gif" in joined or "webp" in joined:
                score = 0
            elif accept == "" or "file" in joined:
                score = 10
            if "video" in joined or "audio" in joined:
                score += 100
            scored.append((score, inp))
        except Exception:
            scored.append((50, inp))
    scored.sort(key=lambda x: x[0])
    return [inp for _, inp in scored]


def send_image_path_to_file_input_anywhere(driver, image_path, preferred_inputs=None):
    """
    main document와 iframe 내부의 input[type=file]을 모두 찾아 image_path를 send_keys 한다.
    find_editor_image_file_inputs()가 main에서 찾은 input을 먼저 시도하고,
    실패하면 iframe까지 순회한다.
    """
    if not image_path or not os.path.exists(image_path):
        return False

    if getattr(driver, "_filechooser_upload_used", False):
        print("이미지 파일 선택창 이벤트로 업로드 처리 완료:", os.path.basename(image_path))
        clear_file_upload_automation(driver)
        return True

    # 1) main document의 preferred input 먼저 시도
    driver.switch_to.default_content()
    tried = 0
    if preferred_inputs:
        for inp in sort_file_inputs_for_image(preferred_inputs):
            tried += 1
            try:
                make_file_input_sendable(driver, inp)
                try:
                    driver.execute_script("arguments[0].value = \"\";", inp)
                except Exception:
                    pass
                inp.send_keys(image_path)
                time.sleep(0.4)
                close_native_file_dialogs("body_input_send_keys")
                print("이미지 file input 전송 완료(main preferred):", os.path.basename(image_path))
                clear_file_upload_automation(driver)
                return True
            except Exception as e:
                print("preferred file input 전송 실패:", str(e)[:80])

    # 2) main document 전체 input 시도
    try:
        inputs = sort_file_inputs_for_image(driver.find_elements(By.XPATH, '//input[@type="file"]'))
        for inp in inputs:
            tried += 1
            try:
                make_file_input_sendable(driver, inp)
                try:
                    driver.execute_script("arguments[0].value = \"\";", inp)
                except Exception:
                    pass
                inp.send_keys(image_path)
                time.sleep(0.4)
                close_native_file_dialogs("body_main_send_keys")
                print("이미지 file input 전송 완료(main):", os.path.basename(image_path))
                clear_file_upload_automation(driver)
                return True
            except Exception as e:
                print("main file input 전송 실패:", str(e)[:80])
    except Exception:
        pass

    # 3) iframe 내부 input 시도
    driver.switch_to.default_content()
    try:
        iframes = driver.find_elements(By.TAG_NAME, "iframe")
        for i, iframe in enumerate(iframes):
            try:
                driver.switch_to.default_content()
                driver.switch_to.frame(iframe)
                inputs = sort_file_inputs_for_image(driver.find_elements(By.XPATH, '//input[@type="file"]'))
                for inp in inputs:
                    tried += 1
                    try:
                        make_file_input_sendable(driver, inp)
                        try:
                            driver.execute_script("arguments[0].value = \"\";", inp)
                        except Exception:
                            pass
                        inp.send_keys(image_path)
                        time.sleep(0.4)
                        driver.switch_to.default_content()
                        close_native_file_dialogs("body_iframe_send_keys")
                        print(f"이미지 file input 전송 완료(iframe {i}):", os.path.basename(image_path))
                        clear_file_upload_automation(driver)
                        return True
                    except Exception as e:
                        print(f"iframe {i} file input 전송 실패:", str(e)[:80])
            except Exception:
                pass
            finally:
                driver.switch_to.default_content()
    except Exception:
        pass

    driver.switch_to.default_content()
    clear_file_upload_automation(driver)
    print("이미지 file input 전송 전체 실패 / 시도 input 수:", tried)
    return False


def dump_image_upload_debug(driver, reason=""):
    """이미지 업로드 UI 디버그 저장."""
    driver.switch_to.default_content()
    try:
        path = get_debug_path("debug_image_upload_ui.txt")
        info = driver.execute_script(r"""
            const nodes = Array.from(document.querySelectorAll('input,button,a,li,span,div[role="button"],div[role="menuitem"],label'));
            return nodes.map((el, i) => {
                const r = el.getBoundingClientRect();
                return {
                    i,
                    tag: el.tagName,
                    id: el.id || '',
                    name: el.getAttribute('name') || '',
                    type: el.getAttribute('type') || '',
                    accept: el.getAttribute('accept') || '',
                    cls: (el.className || '').toString().slice(0,120),
                    text: ((el.innerText || el.textContent || '').trim()).slice(0,120),
                    aria: el.getAttribute('aria-label') || '',
                    title: el.getAttribute('title') || '',
                    visible: !!(r.width && r.height),
                    x: Math.round(r.x), y: Math.round(r.y), w: Math.round(r.width), h: Math.round(r.height)
                };
            });
        """)
        with open(path, "w", encoding="utf-8") as f:
            f.write("REASON: " + str(reason) + "\n")
            for row in info:
                f.write(str(row) + "\n")
        print("이미지 업로드 디버그 저장:", path)
    except Exception as e:
        print("이미지 업로드 디버그 저장 실패:", str(e)[:80])

def inject_xhr_interceptor(driver):
    """
    티스토리 이미지 업로드 XHR 응답을 가로채서
    window.__tistory_upload_urls 배열에 CDN URL을 모아둔다.
    이미 주입된 경우 중복 주입을 피한다.
    """
    try:
        driver.execute_script("""
            if (window.__tistory_xhr_hooked) return;
            window.__tistory_xhr_hooked = true;
            window.__tistory_upload_urls = window.__tistory_upload_urls || [];

            const _open = XMLHttpRequest.prototype.open;
            const _send = XMLHttpRequest.prototype.send;

            XMLHttpRequest.prototype.open = function(method, url) {
                this.__url = url || '';
                return _open.apply(this, arguments);
            };

            XMLHttpRequest.prototype.send = function() {
                this.addEventListener('load', function() {
                    try {
                        const u = this.__url || '';
                        if (!u.includes('upload') && !u.includes('image') && !u.includes('attach')) return;
                        const text = this.responseText || '';
                        if (!text) return;
                        const json = JSON.parse(text);

                        function collect(obj) {
                            if (!obj || typeof obj !== 'object') return;
                            for (const k in obj) {
                                const v = obj[k];
                                if (typeof v === 'string' &&
                                    (v.includes('kakaocdn') || v.includes('daumcdn') || v.includes('tistory')) &&
                                    (v.startsWith('http://') || v.startsWith('https://'))) {
                                    window.__tistory_upload_urls.push(v);
                                } else if (typeof v === 'object') {
                                    collect(v);
                                }
                            }
                        }
                        collect(json);
                    } catch(e) {}
                });
                return _send.apply(this, arguments);
            };

            // fetch도 인터셉트
            const _fetch = window.fetch;
            window.fetch = function(input, init) {
                const url = (typeof input === 'string') ? input : (input && input.url) || '';
                return _fetch.apply(this, arguments).then(function(resp) {
                    try {
                        if (!url.includes('upload') && !url.includes('image') && !url.includes('attach')) return resp;
                        resp.clone().json().then(function(json) {
                            function collect(obj) {
                                if (!obj || typeof obj !== 'object') return;
                                for (const k in obj) {
                                    const v = obj[k];
                                    if (typeof v === 'string' &&
                                        (v.includes('kakaocdn') || v.includes('daumcdn') || v.includes('tistory')) &&
                                        (v.startsWith('http://') || v.startsWith('https://'))) {
                                        window.__tistory_upload_urls.push(v);
                                    } else if (typeof v === 'object') {
                                        collect(v);
                                    }
                                }
                            }
                            collect(json);
                        }).catch(function(){});
                    } catch(e) {}
                    return resp;
                });
            };
        """)
    except Exception as e:
        print("XHR 인터셉터 주입 실패(무시):", str(e)[:80])


def get_xhr_intercepted_urls(driver):
    """
    inject_xhr_interceptor()가 모아둔 CDN URL 목록을 가져온다.
    """
    try:
        urls = driver.execute_script("return window.__tistory_upload_urls || [];")
        return list(urls) if urls else []
    except Exception:
        return []


def clear_xhr_interceptor_urls(driver):
    """
    window.__tistory_upload_urls 배열을 비워서
    다음 이미지 업로드 시 새 URL만 감지할 수 있게 초기화한다.
    """
    try:
        driver.execute_script("window.__tistory_upload_urls = [];")
    except Exception:
        pass


def close_editor_image_overlay(driver):
    """
    이미지 업로드 후 에디터에 이미지 편집 툴바/레이어가 열려 있으면 ESC 또는
    바깥 클릭으로 닫는다. 다음 이미지 업로드 전과 발행 레이어 열기 전에 호출한다.
    """
    try:
        # ESC 키로 편집 레이어 닫기
        body = driver.find_element(By.TAG_NAME, "body")
        body.send_keys(Keys.ESCAPE)
        time.sleep(0.2)
    except Exception:
        pass

    try:
        # 에디터 외부(툴바 위)를 클릭해 포커스 이동
        driver.execute_script("""
            // 편집 관련 레이어/팝업/오버레이 닫기 시도
            const overlays = document.querySelectorAll(
                '.layer_photo, .photo-edit-layer, .image-edit-layer, ' +
                '[class*="image-edit"], [class*="img-edit"], [class*="photo-edit"], ' +
                '[class*="imageOption"], [class*="imageToolbar"]'
            );
            overlays.forEach(function(el) {
                try {
                    // 닫기 버튼 클릭 시도
                    const closeBtn = el.querySelector('button[class*="close"], button[aria-label*="닫"], .btn_close');
                    if (closeBtn) { closeBtn.click(); return; }
                    // 없으면 레이어 자체를 숨김
                    el.style.display = 'none';
                } catch(e) {}
            });

            // 에디터 바깥(제목 영역)에 클릭 이벤트 발생시켜 포커스 이동
            const titleEl = document.querySelector('#post-title-inp, .textarea_tit');
            if (titleEl) {
                titleEl.dispatchEvent(new MouseEvent('mousedown', {bubbles: true}));
                titleEl.dispatchEvent(new MouseEvent('mouseup', {bubbles: true}));
            }
        """)
        time.sleep(0.15)
    except Exception:
        pass


def upload_one_body_image_to_tistory(driver, image_path, before_urls):
    """
    D:/thumb/body에 저장된 이미지 1개를 티스토리 에디터 이미지 업로드로 올리고,
    새로 생긴 CDN URL을 반환한다.

    URL 감지 방법 (순서대로):
    1) XHR/fetch 인터셉터가 잡은 응답 JSON 안의 CDN URL  ← 업로드 직전 배열 초기화로 정확도 보장
    2) 에디터 DOM <img> 태그의 src
    """
    if not image_path or not os.path.exists(image_path):
        return ""

    driver.switch_to.default_content()

    # 이전 이미지 업로드 후 열린 편집 레이어/툴바 닫기
    close_editor_image_overlay(driver)

    # XHR 인터셉터 주입 (이미 있으면 무시됨)
    inject_xhr_interceptor(driver)

    # 업로드 직전 XHR 배열 초기화 → 이번 업로드의 URL만 감지
    clear_xhr_interceptor_urls(driver)

    # DOM 기준 스냅샷도 갱신
    before_dom_urls = set(get_editor_uploaded_image_urls(driver))

    prepare_file_upload_automation(driver, image_path)
    inputs = find_editor_image_file_inputs(driver)

    if getattr(driver, "_filechooser_upload_used", False):
        uploaded = True
    elif not inputs:
        print("본문 이미지 업로드 input 못찾음:", image_path)
        clear_file_upload_automation(driver)
        return ""
    else:
        uploaded = False

        for inp in inputs:
            try:
                driver.execute_script("""
                    const el = arguments[0];
                    el.removeAttribute('hidden');
                    el.style.display = 'block';
                    el.style.visibility = 'visible';
                    el.style.opacity = 1;
                    el.style.width = '1px';
                    el.style.height = '1px';
                """, inp)
            except Exception:
                pass

            try:
                inp.send_keys(image_path)
                close_native_file_dialogs("body_url_upload_send_keys")
                uploaded = True
                break
            except Exception:
                continue

    if not uploaded:
        print("본문 이미지 파일 전송 실패:", image_path)
        clear_file_upload_automation(driver)
        return ""

    # 업로드 완료 후 새 이미지 URL 기다림
    # 1순위: XHR 인터셉터(배열 초기화 후라 이번 업로드 URL만 들어옴)
    # 2순위: DOM <img> 방식
    start = time.time()
    while time.time() - start < 30:
        # 1) XHR 인터셉터 — 배열을 초기화했으므로 리스트에 있으면 바로 이번 업로드 URL
        xhr_urls = get_xhr_intercepted_urls(driver)
        if xhr_urls:
            url = xhr_urls[-1]
            print("본문 이미지 XHR URL 감지:", url[:100])
            clear_file_upload_automation(driver)
            return url

        # 2) DOM <img> 방식 (폴백)
        dom_urls = get_editor_uploaded_image_urls(driver)
        new_dom = [u for u in dom_urls if u not in before_dom_urls and u not in before_urls]
        if new_dom:
            url = new_dom[-1]
            print("본문 이미지 DOM URL 감지:", url[:100])
            clear_file_upload_automation(driver)
            return url

        time.sleep(0.3)

    print("본문 이미지 업로드 URL 추출 실패:", image_path)
    clear_file_upload_automation(driver)
    try:
        debug_path = get_debug_path("debug_body_image_upload.html")
        with open(debug_path, "w", encoding="utf-8") as f:
            f.write(driver.page_source)
        print("본문 이미지 업로드 디버그 저장:", debug_path)
    except Exception:
        pass
    return ""



def detect_body_image_kind(before_html, after_html):
    """
    엑셀 기록용 본문 이미지 종류 판정.

    upload  = 원래 base64 이미지가 있었고, 최종 HTML에는 base64가 없음
    base64  = 원래 base64 이미지가 있었고, 최종 HTML에도 base64가 남아 있음
    mixed   = 일부 base64는 URL로 바뀌었지만 일부는 남아 있음
    none    = 원래 본문 base64 이미지가 없음
    """
    before = str(before_html or "")
    after = str(after_html or "")

    before_count = len(re.findall(r"data:image/[^;]+;base64,", before, flags=re.IGNORECASE))
    after_count = len(re.findall(r"data:image/[^;]+;base64,", after, flags=re.IGNORECASE))

    if before_count == 0:
        return "none"

    if after_count == 0:
        return "upload"

    if after_count < before_count:
        return "mixed"

    return "base64"



def clear_editor_body_before_final_html(driver):
    """
    본문 이미지 업로드 과정에서 티스토리 에디터에 삽입된 이미지/임시 본문을 제거.
    이후 input_body()가 최종 HTML 전체를 다시 넣도록 한다.

    문제:
    - 본문 이미지 URL을 얻기 위해 이미지 업로드를 하면 에디터 본문에 이미지가 삽입됨
    - 이 상태를 안 비우면 최종 글에 그림만 남을 수 있음
    """
    driver.switch_to.default_content()

    try:
        result = driver.execute_script("""
            function fire(el) {
                if (!el) return;
                el.dispatchEvent(new Event('input', {bubbles:true}));
                el.dispatchEvent(new Event('change', {bubbles:true}));
                el.dispatchEvent(new KeyboardEvent('keydown', {bubbles:true}));
                el.dispatchEvent(new KeyboardEvent('keyup', {bubbles:true}));
                el.dispatchEvent(new FocusEvent('blur', {bubbles:true}));
            }

            function bad(el) {
                const id = (el.id || '').toLowerCase();
                const name = (el.name || '').toLowerCase();
                const ph = (el.getAttribute('placeholder') || '').toLowerCase();
                const cls = (el.className || '').toString().toLowerCase();

                if (id.includes('post-title') || id.includes('title')) return true;
                if (id.includes('tag') || name.includes('tag') || ph.includes('태그')) return true;
                if (id.includes('urlpublish') || id.includes('url') || name.includes('url')) return true;
                if (ph.includes('제목')) return true;

                return false;
            }

            let cleared = [];

            // CodeMirror 구버전
            for (const el of Array.from(document.querySelectorAll('.CodeMirror'))) {
                try {
                    if (!el.CodeMirror) continue;
                    const cm = el.CodeMirror;
                    cm.setValue('');
                    cm.save && cm.save();

                    const ta = cm.getTextArea ? cm.getTextArea() : null;
                    if (ta) {
                        ta.value = '';
                        fire(ta);
                    }

                    fire(el);
                    cleared.push('CodeMirror');
                } catch(e) {}
            }

            // contenteditable 본문
            const editables = Array.from(document.querySelectorAll('[contenteditable], [contenteditable="true"], [contenteditable=""]'));
            if (
                document.body &&
                !editables.includes(document.body) &&
                (
                    document.designMode === 'on' ||
                    document.body.isContentEditable ||
                    String(document.body.getAttribute('contenteditable') || '').toLowerCase() !== ''
                )
            ) {
                editables.push(document.body);
            }

            for (const el of editables) {
                try {
                    if (bad(el)) continue;

                    const r = el.getBoundingClientRect();
                    if (r.width <= 0 || r.height <= 0) continue;

                    el.focus();
                    el.innerHTML = '';
                    el.textContent = '';
                    fire(el);
                    cleared.push('contenteditable');
                } catch(e) {}
            }

            // textarea 본문
            for (const ta of Array.from(document.querySelectorAll('textarea'))) {
                try {
                    if (bad(ta)) continue;

                    const r = ta.getBoundingClientRect();
                    if (r.width <= 0 || r.height <= 0) continue;

                    const setter = Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype, 'value').set;
                    setter.call(ta, '');
                    ta.value = '';
                    fire(ta);
                    cleared.push('textarea');
                } catch(e) {}
            }

            return cleared;
        """)

        print("본문 이미지 업로드 후 에디터 초기화:", result)
        time.sleep(0.15)
        return True

    except Exception as e:
        print("본문 에디터 초기화 실패:", str(e)[:120])
        return False



def save_and_remove_body_base64_images(html_text, title):
    """
    본문 base64 이미지를 D:/thumb/body에 저장하고,
    HTML 본문에서는 base64 이미지 태그를 제거한다.

    이유:
    - 티스토리 기본모드 전환/예약 발행 과정에서 큰 base64 이미지가 있으면
      본문 전체가 비는 문제가 생길 수 있음.
    - 대표이미지는 별도로 정상 업로드되므로, 본문 텍스트 안정성을 우선한다.
    """
    if not html_text:
        return html_text, 0

    text = str(html_text)
    os.makedirs(BODY_IMAGE_DIR, exist_ok=True)

    safe_title = sanitize_filename(title)
    saved_count = 0

    pattern = re.compile(
        r'<img\b[^>]*?\bsrc\s*=\s*["\']data:image/([a-zA-Z0-9+.-]+);base64,([^"\']+)["\'][^>]*>',
        flags=re.IGNORECASE | re.DOTALL
    )

    def repl(m):
        nonlocal saved_count

        ext = (m.group(1) or "png").lower()
        b64 = m.group(2)

        if ext in ("jpeg", "jpg"):
            file_ext = "jpg"
        elif ext == "webp":
            file_ext = "webp"
        elif ext == "gif":
            file_ext = "gif"
        else:
            file_ext = "png"

        saved_count += 1
        filename = f"{safe_title}_{saved_count}.{file_ext}"
        out_path = os.path.join(BODY_IMAGE_DIR, filename)

        try:
            clean_b64 = re.sub(r"\s+", "", b64)
            data = base64.b64decode(clean_b64)

            if not os.path.exists(out_path) or os.path.getsize(out_path) == 0:
                with open(out_path, "wb") as f:
                    f.write(data)

        except Exception as e:
            print("본문 base64 이미지 저장 실패:", str(e)[:120])
            # 저장 실패해도 본문 안정성을 위해 이미지 태그는 제거
            return ""

        return ""

    new_text = pattern.sub(repl, text)

    if saved_count:
        print(f"본문 base64 이미지 저장 후 본문에서 제거: {saved_count}개 → {BODY_IMAGE_DIR}")

    return new_text, saved_count




def ensure_pillow_for_webp():
    """WebP 변환용 Pillow를 불러온다. 없으면 자동 설치 후 다시 불러온다."""
    try:
        from PIL import Image, ImageOps
        return Image, ImageOps
    except Exception:
        print("  📦 Pillow 설치 중(WebP 변환용)...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "Pillow", "-q"])
        from PIL import Image, ImageOps
        return Image, ImageOps


def make_unique_body_image_path(stem, ext="webp"):
    """D:/thumb/body 안에서 중복되지 않는 이미지 파일 경로 생성"""
    os.makedirs(BODY_IMAGE_DIR, exist_ok=True)
    stem = sanitize_filename(stem or "body_image")
    ext = str(ext or "webp").lower().lstrip(".")
    idx = 1
    while True:
        out_path = os.path.join(BODY_IMAGE_DIR, f"{stem}_{idx}.{ext}")
        if not os.path.exists(out_path) or os.path.getsize(out_path) == 0:
            return out_path
        idx += 1


def save_image_bytes_as_webp(image_bytes, title, index_hint=None):
    """
    원본 이미지 bytes를 WebP로 변환해 저장하고 경로를 반환한다.
    WebP 변환 실패 시 예외를 발생시켜 상위에서 태그 제거만 하도록 한다.
    """
    Image, ImageOps = ensure_pillow_for_webp()
    stem = sanitize_filename(title or "body_image")
    if index_hint:
        stem = f"{stem}_{index_hint}"
    out_path = make_unique_body_image_path(stem, "webp")

    with Image.open(io.BytesIO(image_bytes)) as img:
        try:
            img = ImageOps.exif_transpose(img)
        except Exception:
            pass

        # WebP는 RGB/RGBA/L 정도가 안전하다. 투명 PNG는 RGBA 유지.
        if img.mode not in ("RGB", "RGBA", "L"):
            if "A" in img.getbands():
                img = img.convert("RGBA")
            else:
                img = img.convert("RGB")

        save_kwargs = {
            "format": "WEBP",
            "quality": int(BODY_WEBP_QUALITY),
            "method": 6,
        }
        if BODY_WEBP_LOSSLESS:
            save_kwargs["lossless"] = True
        img.save(out_path, **save_kwargs)

    return out_path


def save_image_bytes_to_webp_path(image_bytes, out_path, quality=None, lossless=None):
    """이미지 bytes를 지정한 경로의 WebP 파일로 저장한다."""
    if not image_bytes:
        raise ValueError("empty image bytes")

    Image, ImageOps = ensure_pillow_for_webp()
    os.makedirs(os.path.dirname(out_path), exist_ok=True)

    with Image.open(io.BytesIO(image_bytes)) as img:
        try:
            img = ImageOps.exif_transpose(img)
        except Exception:
            pass

        # GIF/팔레트/CMYK 등은 WebP 저장 가능 모드로 변환
        if getattr(img, "is_animated", False):
            try:
                img.seek(0)
            except Exception:
                pass

        if img.mode not in ("RGB", "RGBA", "L"):
            if "A" in img.getbands():
                img = img.convert("RGBA")
            else:
                img = img.convert("RGB")

        save_kwargs = {
            "format": "WEBP",
            "quality": int(quality if quality is not None else BODY_WEBP_QUALITY),
            "method": 6,
        }
        if bool(lossless if lossless is not None else BODY_WEBP_LOSSLESS):
            save_kwargs["lossless"] = True

        img.save(out_path, **save_kwargs)

    return out_path


def ensure_body_upload_path_is_webp(image_path):
    """툴바 업로드 직전 경로가 반드시 WebP가 되도록 보정한다."""
    if not image_path or not os.path.exists(image_path):
        return ""

    if not CONVERT_BODY_IMAGES_TO_WEBP:
        return image_path

    if str(image_path).lower().endswith(".webp"):
        return image_path

    try:
        with open(image_path, "rb") as f:
            data = f.read()
        stem = sanitize_filename(os.path.splitext(os.path.basename(image_path))[0])
        out_path = make_unique_body_image_path(stem, "webp")
        save_image_bytes_to_webp_path(
            data,
            out_path,
            quality=BODY_WEBP_QUALITY,
            lossless=BODY_WEBP_LOSSLESS,
        )
        print("본문 이미지 업로드 직전 WebP 변환:", image_path, "→", out_path)
        return out_path
    except Exception as e:
        print("본문 이미지 WebP 변환 실패 - PNG/JPG 업로드 방지를 위해 건너뜀:", image_path, str(e)[:120])
        return ""

def save_and_remove_body_images_for_toolbar(html_text, title, html_folder=None):
    """
    본문 안의 <img> 태그를 모두 제거하고, 삽입 가능한 이미지 파일을
    D:/thumb/body에 저장한 뒤 경로 목록을 반환한다.

    WebP 흐름:
    1) HTML/base64/로컬/원격 이미지를 읽는다.
    2) CONVERT_BODY_IMAGES_TO_WEBP=True이면 D:/thumb/body/*.webp 로 변환 저장한다.
    3) 이미지 제거 HTML만 HTML 모드에 입력한다.
    4) 기본모드 전환 후 marker 위치마다 WebP 파일을 툴바로 업로드한다.
    """
    if not html_text:
        return html_text, []

    text = str(html_text)
    os.makedirs(BODY_IMAGE_DIR, exist_ok=True)

    safe_title = sanitize_filename(title)
    saved_paths = []

    img_pattern = re.compile(
        r'<img\b[^>]*?\bsrc\s*=\s*(["\'])(.*?)\1[^>]*>',
        flags=re.IGNORECASE | re.DOTALL
    )

    def guess_ext_from_src(src, default="png"):
        src_no_query = str(src).split("?", 1)[0].split("#", 1)[0]
        ext = os.path.splitext(src_no_query)[1].lower().lstrip(".")
        if ext in ("jpg", "jpeg", "png", "webp", "gif"):
            return "jpg" if ext == "jpeg" else ext
        return default

    def unique_raw_path(ext):
        idx = len(saved_paths) + 1
        ext = str(ext or "png").lower().lstrip(".")
        while True:
            out_path = os.path.join(BODY_IMAGE_DIR, f"{safe_title}_{idx}.{ext}")
            if not os.path.exists(out_path) or os.path.getsize(out_path) == 0:
                return out_path
            idx += 1

    def save_image_bytes(image_bytes, original_ext="png"):
        """이미지 bytes를 WebP 또는 원본 확장자로 저장한다."""
        if not image_bytes:
            return ""

        if CONVERT_BODY_IMAGES_TO_WEBP:
            return save_image_bytes_as_webp(
                image_bytes,
                title=safe_title,
                index_hint=len(saved_paths) + 1,
            )

        ext = (original_ext or "png").lower()
        if ext == "jpeg":
            ext = "jpg"
        if ext not in ("jpg", "png", "webp", "gif"):
            ext = "png"
        out_path = unique_raw_path(ext)
        with open(out_path, "wb") as f:
            f.write(image_bytes)
        return out_path

    def read_src_bytes(src):
        """img src에서 이미지 bytes와 추정 확장자를 반환한다."""
        src = str(src or "").strip()
        if not src:
            return b"", "png"

        # 1) data:image/...;base64,...
        data_match = re.match(
            r"data:image/([a-zA-Z0-9+.-]+);base64,(.*)$",
            src,
            flags=re.IGNORECASE | re.DOTALL
        )
        if data_match:
            ext = (data_match.group(1) or "png").lower()
            if ext == "jpeg":
                ext = "jpg"
            clean_b64 = re.sub(r"\s+", "", data_match.group(2))
            return base64.b64decode(clean_b64), ext

        # 2) 원격 이미지 URL
        if src.startswith("http://") or src.startswith("https://"):
            ext = guess_ext_from_src(src)
            req = urllib.request.Request(
                src,
                headers={"User-Agent": "Mozilla/5.0"},
            )
            with urllib.request.urlopen(req, timeout=30) as resp:
                return resp.read(), ext

        # 3) file:///D:/... 또는 file:///C:/...
        if src.startswith("file://"):
            parsed = urlparse(src)
            local_path = urllib.request.url2pathname(parsed.path)
            if re.match(r"^/[A-Za-z]:", local_path):
                local_path = local_path[1:]
            if os.path.exists(local_path):
                ext = guess_ext_from_src(local_path)
                with open(local_path, "rb") as f:
                    return f.read(), ext

        # 4) 로컬 절대/상대 경로
        candidates = [src]
        if html_folder:
            candidates.append(os.path.join(html_folder, src))
            candidates.append(os.path.join(html_folder, os.path.basename(src)))

        for candidate in candidates:
            candidate = str(candidate).strip()
            if candidate and os.path.exists(candidate):
                ext = guess_ext_from_src(candidate)
                with open(candidate, "rb") as f:
                    return f.read(), ext

        return b"", "png"

    def repl(match):
        src = match.group(2)
        out_path = ""
        try:
            image_bytes, ext = read_src_bytes(src)
            out_path = save_image_bytes(image_bytes, ext)
            if out_path:
                saved_paths.append(out_path)
                if CONVERT_BODY_IMAGES_TO_WEBP:
                    print("본문 이미지 WebP 저장:", out_path)
                else:
                    print("본문 이미지 저장:", out_path)
            else:
                print("본문 이미지 저장 실패 - 태그만 제거:", str(src)[:120])
        except Exception as e:
            print("본문 이미지 저장/WebP 변환 예외 - 태그만 제거:", str(e)[:160])

        # 텍스트 보존 + 원래 이미지 위치 보존을 위해 자리표시자를 남긴다.
        # 기본모드 전환 후 이 marker를 찾아 툴바 업로드 이미지를 해당 위치로 이동/삽입한다.
        if out_path:
            marker_index = len(saved_paths)
            marker = f"__TSTORY_BODY_IMAGE_{marker_index}__"
            return f'\n<p data-tstory-body-image-slot="{marker_index}" style="text-align:center;">{marker}</p>\n'

        return ""

    new_text = img_pattern.sub(repl, text)

    if saved_paths:
        mode = "WebP" if CONVERT_BODY_IMAGES_TO_WEBP else "원본"
        print(f"본문 이미지 {mode} 저장 후 HTML에서 제거: {len(saved_paths)}개 → {BODY_IMAGE_DIR}")
    else:
        print("본문 이미지 없음 또는 저장 가능한 이미지 없음")

    return new_text, saved_paths


def accept_tistory_mode_alerts(driver, max_wait=3.0):
    """
    HTML 모드 <-> 기본모드 전환 때 뜨는 확인 alert를 자동으로 승인한다.
    alert를 승인하지 않으면 화면에는 '전환 완료'처럼 보여도 실제로는 CodeMirror에 남을 수 있다.
    """
    end = time.time() + max_wait
    accepted = False

    while time.time() < end:
        try:
            alert = driver.switch_to.alert
            text = alert.text
            alert.accept()
            accepted = True
            print("모드 전환 alert 승인:", str(text).replace("\n", " ")[:100])
            time.sleep(0.25)
            continue
        except Exception:
            pass

        try:
            clicked = driver.execute_script("""
                const nodes = Array.from(document.querySelectorAll('button,a,span,div[role="button"]'));
                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }
                for (const el of nodes) {
                    const t = (el.innerText || el.textContent || '').trim();
                    const r = el.getBoundingClientRect();
                    if (!visible(el)) continue;
                    if (r.width > 260 || r.height > 120) continue;
                    if (t === '확인' || t === '변경' || t.includes('확인')) {
                        el.click();
                        return t;
                    }
                }
                return '';
            """)
            if clicked:
                accepted = True
                print("모드 전환 확인 버튼 클릭:", str(clicked).replace("\n", " ")[:80])
                time.sleep(0.25)
                continue
        except Exception:
            pass

        time.sleep(0.1)

    return accepted



def is_basic_mode_ready(driver):
    """
    실제 기본모드 준비 여부 확인.
    v3: 기본모드 본문 editor가 iframe 안에 있는 경우까지 확인한다.
    """
    def info_current_context():
        return driver.execute_script("""
            function visible(el) {
                const r = el.getBoundingClientRect();
                return r.width > 0 && r.height > 0;
            }
            function bad(el) {
                const id = (el.id || '').toLowerCase();
                const name = (el.getAttribute('name') || '').toLowerCase();
                const ph = (el.getAttribute('placeholder') || '').toLowerCase();
                const cls = (el.className || '').toString().toLowerCase();
                if (id.includes('post-title') || id.includes('title')) return true;
                if (id.includes('tag') || name.includes('tag') || ph.includes('태그')) return true;
                if (id.includes('urlpublish') || id.includes('url') || name.includes('url')) return true;
                if (ph.includes('제목')) return true;
                if (cls.includes('tag')) return true;
                return false;
            }
            const cmVisible = Array.from(document.querySelectorAll('.CodeMirror, .cm-editor, .cm-content')).some(el => {
                try { return visible(el); } catch(e) { return false; }
            });
            let editableFound = false;
            let editableLen = 0;
            for (const el of Array.from(document.querySelectorAll('[contenteditable="true"], [contenteditable=""]'))) {
                if (bad(el)) continue;
                if (!visible(el)) continue;
                editableFound = true;
                editableLen = Math.max(editableLen, (el.innerText || el.textContent || el.innerHTML || '').length);
            }
            return {cmVisible, editableFound, editableLen};
        """)

    any_editable = False
    any_cm = False

    driver.switch_to.default_content()
    try:
        info = info_current_context()
        any_editable = any_editable or bool(info and info.get("editableFound"))
        any_cm = any_cm or bool(info and info.get("cmVisible"))
    except Exception:
        pass

    try:
        iframes = driver.find_elements(By.TAG_NAME, "iframe")
        for iframe in iframes:
            try:
                driver.switch_to.frame(iframe)
                info = info_current_context()
                any_editable = any_editable or bool(info and info.get("editableFound"))
                any_cm = any_cm or bool(info and info.get("cmVisible"))
            except Exception:
                pass
            finally:
                driver.switch_to.default_content()
    except Exception:
        pass

    driver.switch_to.default_content()
    return bool(any_editable and not any_cm)


def wait_basic_mode_ready(driver, timeout=8.0):
    """기본모드 contenteditable이 보일 때까지 대기. iframe 내부까지 확인한다."""
    end = time.time() + timeout
    last_info = None

    def collect_info():
        info = {"cmVisible": False, "editableFound": False, "editableLen": 0, "contexts": []}
        js = """
            function visible(el) {
                const r = el.getBoundingClientRect();
                return r.width > 0 && r.height > 0;
            }
            function bad(el) {
                const id = (el.id || '').toLowerCase();
                const name = (el.getAttribute('name') || '').toLowerCase();
                const ph = (el.getAttribute('placeholder') || '').toLowerCase();
                const cls = (el.className || '').toString().toLowerCase();
                if (id.includes('post-title') || id.includes('title')) return true;
                if (id.includes('tag') || name.includes('tag') || ph.includes('태그')) return true;
                if (id.includes('urlpublish') || id.includes('url') || name.includes('url')) return true;
                if (ph.includes('제목')) return true;
                if (cls.includes('tag')) return true;
                return false;
            }
            const cmVisible = Array.from(document.querySelectorAll('.CodeMirror, .cm-editor, .cm-content')).some(el => {
                try { return visible(el); } catch(e) { return false; }
            });
            let editableFound = false;
            let editableLen = 0;
            for (const el of Array.from(document.querySelectorAll('[contenteditable="true"], [contenteditable=""]'))) {
                if (bad(el)) continue;
                if (!visible(el)) continue;
                editableFound = true;
                editableLen = Math.max(editableLen, (el.innerText || el.textContent || el.innerHTML || '').length);
            }
            return {cmVisible, editableFound, editableLen};
        """
        driver.switch_to.default_content()
        try:
            cur = driver.execute_script(js)
            info["cmVisible"] = info["cmVisible"] or bool(cur.get("cmVisible"))
            info["editableFound"] = info["editableFound"] or bool(cur.get("editableFound"))
            info["editableLen"] = max(info["editableLen"], int(cur.get("editableLen") or 0))
            info["contexts"].append({"main": cur})
        except Exception:
            pass
        try:
            iframes = driver.find_elements(By.TAG_NAME, "iframe")
            for i, iframe in enumerate(iframes):
                try:
                    driver.switch_to.frame(iframe)
                    cur = driver.execute_script(js)
                    info["cmVisible"] = info["cmVisible"] or bool(cur.get("cmVisible"))
                    info["editableFound"] = info["editableFound"] or bool(cur.get("editableFound"))
                    info["editableLen"] = max(info["editableLen"], int(cur.get("editableLen") or 0))
                    info["contexts"].append({"iframe": i, "info": cur})
                except Exception:
                    pass
                finally:
                    driver.switch_to.default_content()
        except Exception:
            pass
        driver.switch_to.default_content()
        info["ok"] = bool(info["editableFound"] and not info["cmVisible"])
        return info

    while time.time() < end:
        accept_tistory_mode_alerts(driver, max_wait=0.3)
        last_info = collect_info()
        if last_info.get("ok"):
            print("기본모드 실제 확인 완료:", {k:v for k,v in last_info.items() if k != "contexts"})
            return True
        time.sleep(0.2)

    print("기본모드 실제 확인 실패:", {k:v for k,v in (last_info or {}).items() if k != "contexts"})
    return False

def ensure_basic_mode(driver):
    """
    글쓰기 화면을 실제 기본모드로 맞춘다.
    CodeMirror가 보이면 아직 HTML 모드로 보고, alert 승인까지 처리한 뒤
    contenteditable 본문이 보일 때만 성공으로 반환한다.
    """
    driver.switch_to.default_content()

    if is_basic_mode_ready(driver):
        print("기본모드 확인 완료")
        return True

    try:
        opened = safe_click(driver, [
            '//*[@id="editor-mode-layer-btn-open"]',
            '//button[contains(.,"HTML")]',
            '//button[contains(.,"마크다운")]',
            '//button[contains(.,"기본모드")]',
            '//*[self::button or self::a or @role="button"][contains(.,"HTML")]',
            '//*[self::button or self::a or @role="button"][contains(.,"마크다운")]',
            '//*[self::button or self::a or @role="button"][contains(.,"기본모드")]'
        ], timeout=1.5)

        if not opened:
            opened = bool(driver.execute_script("""
                const nodes = Array.from(document.querySelectorAll('button,a,span,div[role="button"]'));
                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }
                let candidates = [];
                for (const el of nodes) {
                    const t = (el.innerText || el.textContent || '').trim();
                    const r = el.getBoundingClientRect();
                    if (!visible(el)) continue;
                    if (r.width > 260 || r.height > 120) continue;
                    if (t === 'HTML' || t === '마크다운' || t === '기본모드' || t.includes('HTML')) {
                        candidates.push({el, text:t, area:r.width*r.height, y:r.y});
                    }
                }
                candidates.sort((a,b) => a.area - b.area || a.y - b.y);
                for (const item of candidates) {
                    try { item.el.click(); return true; } catch(e) {}
                }
                return false;
            """))

        time.sleep(0.3)

        clicked = safe_click(driver, [
            '//*[@id="editor-mode-kakao"]',
            '//*[@id="editor-mode-default"]',
            '//button[normalize-space()="기본모드"]',
            '//li[normalize-space()="기본모드"]',
            '//span[normalize-space()="기본모드"]',
            '//*[normalize-space()="기본모드"]'
        ], timeout=1.5)

        if not clicked:
            clicked = bool(driver.execute_script("""
                const nodes = Array.from(document.querySelectorAll('button,a,li,span,div[role="button"]'));
                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }
                let candidates = [];
                for (const el of nodes) {
                    const t = (el.innerText || el.textContent || '').trim();
                    const r = el.getBoundingClientRect();
                    if (!visible(el)) continue;
                    if (r.width > 300 || r.height > 140) continue;
                    if (t === '기본모드') {
                        candidates.push({el, area:r.width*r.height, y:r.y});
                    }
                }
                candidates.sort((a,b) => a.area - b.area || a.y - b.y);
                for (const item of candidates) {
                    try { item.el.click(); return true; } catch(e) {}
                }
                return false;
            """))

        if clicked:
            accept_tistory_mode_alerts(driver, max_wait=3.0)
            if wait_basic_mode_ready(driver, timeout=8.0):
                print("기본모드 전환 완료")
                return True

    except Exception as e:
        print("기본모드 전환 시도 실패:", str(e)[:120])

    print("기본모드 확인 실패 - 계속 진행하지 않음")
    return False


def focus_basic_editor_end(driver):
    """
    기본모드 본문 에디터 끝으로 커서를 이동한다.
    이후 툴바 이미지 삽입 시 텍스트 아래에 이미지가 들어가게 한다.
    """
    js = """
        function bad(el) {
            const id = (el.id || '').toLowerCase();
            const ph = (el.getAttribute('placeholder') || '').toLowerCase();
            const cls = (el.className || '').toString().toLowerCase();
            if (id.includes('post-title') || id.includes('title')) return true;
            if (id.includes('tag') || ph.includes('태그') || ph.includes('제목')) return true;
            if (cls.includes('tag')) return true;
            return false;
        }

        const editables = Array.from(document.querySelectorAll('[contenteditable="true"], [contenteditable=""]'));
        function syncTinyMce(el) {
            try {
                if (window.tinymce && window.tinymce.activeEditor) {
                    window.tinymce.activeEditor.setContent(content);
                    window.tinymce.activeEditor.fire('input');
                    window.tinymce.activeEditor.fire('change');
                    window.tinymce.activeEditor.save();
                }
            } catch(e) {}
            try {
                if (window.parent && window.parent.tinymce && window.parent.tinymce.activeEditor) {
                    window.parent.tinymce.activeEditor.setContent(content);
                    window.parent.tinymce.activeEditor.fire('input');
                    window.parent.tinymce.activeEditor.fire('change');
                    window.parent.tinymce.activeEditor.save();
                }
            } catch(e) {}
            try {
                const textareas = Array.from((window.parent && window.parent.document ? window.parent.document : document).querySelectorAll('textarea'));
                for (const ta of textareas) {
                    const id = (ta.id || '').toLowerCase();
                    const name = (ta.name || '').toLowerCase();
                    const ph = (ta.getAttribute('placeholder') || '').toLowerCase();
                    if (id.includes('title') || id.includes('tag') || name.includes('tag') || ph.includes('제목') || ph.includes('태그')) continue;
                    if ((ta.value || '').length < content.length) {
                        ta.value = content;
                        ta.dispatchEvent(new Event('input', {bubbles:true}));
                        ta.dispatchEvent(new Event('change', {bubbles:true}));
                    }
                }
            } catch(e) {}
            try {
                el.dispatchEvent(new FocusEvent('blur', {bubbles: true}));
                document.dispatchEvent(new Event('input', {bubbles:true}));
                document.dispatchEvent(new Event('change', {bubbles:true}));
            } catch(e) {}
        }

        for (const el of editables) {
            if (bad(el)) continue;
            const r = el.getBoundingClientRect();
            if (r.width <= 0 || r.height <= 0) continue;

            el.focus();
            const range = document.createRange();
            range.selectNodeContents(el);
            range.collapse(false);
            const sel = window.getSelection();
            sel.removeAllRanges();
            sel.addRange(range);
            el.dispatchEvent(new Event('input', {bubbles:true}));
            return {ok:true, len:(el.innerText || el.textContent || '').length};
        }
        return {ok:false};
    """

    driver.switch_to.default_content()
    try:
        result = driver.execute_script(js)
        if result and result.get("ok"):
            return True
    except Exception:
        pass

    try:
        for iframe in driver.find_elements(By.TAG_NAME, "iframe"):
            try:
                driver.switch_to.frame(iframe)
                result = driver.execute_script(js)
                driver.switch_to.default_content()
                if result and result.get("ok"):
                    return True
            except Exception:
                driver.switch_to.default_content()
    except Exception:
        pass

    driver.switch_to.default_content()
    return False


def count_basic_editor_images(driver):
    """
    기본모드 본문 contenteditable 안 이미지 수를 센다.
    UI 아이콘/툴바 이미지는 제외한다.
    """
    js = """
        function bad(el) {
            const id = (el.id || '').toLowerCase();
            const ph = (el.getAttribute('placeholder') || '').toLowerCase();
            const cls = (el.className || '').toString().toLowerCase();
            if (id.includes('post-title') || id.includes('title')) return true;
            if (id.includes('tag') || ph.includes('태그') || ph.includes('제목')) return true;
            if (cls.includes('tag')) return true;
            return false;
        }
        let count = 0;
        for (const el of Array.from(document.querySelectorAll('[contenteditable="true"], [contenteditable=""]'))) {
            if (bad(el)) continue;
            const r = el.getBoundingClientRect();
            if (r.width <= 0 || r.height <= 0) continue;
            count += el.querySelectorAll('img').length;
        }
        return count;
    """

    total = 0
    driver.switch_to.default_content()
    try:
        total += int(driver.execute_script(js) or 0)
    except Exception:
        pass

    try:
        for iframe in driver.find_elements(By.TAG_NAME, "iframe"):
            try:
                driver.switch_to.frame(iframe)
                total += int(driver.execute_script(js) or 0)
                driver.switch_to.default_content()
            except Exception:
                driver.switch_to.default_content()
    except Exception:
        pass

    driver.switch_to.default_content()
    return total



def focus_basic_editor_marker(driver, marker_index):
    """
    기본모드 본문에서 이미지 자리표시자(__TSTORY_BODY_IMAGE_N__)를 찾아
    그 텍스트를 선택하고 커서를 해당 위치에 둔다. main/iframe 모두 탐색.
    """
    marker = f"__TSTORY_BODY_IMAGE_{marker_index}__"
    js = """
        const marker = arguments[0];

        function bad(el) {
            const id = (el.id || '').toLowerCase();
            const ph = (el.getAttribute('placeholder') || '').toLowerCase();
            const cls = (el.className || '').toString().toLowerCase();
            if (id.includes('post-title') || id.includes('title')) return true;
            if (id.includes('tag') || ph.includes('태그') || ph.includes('제목')) return true;
            if (cls.includes('tag')) return true;
            return false;
        }

        function visible(el) {
            const r = el.getBoundingClientRect();
            return r.width > 0 && r.height > 0;
        }

        function findTextNode(root) {
            const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
            let node;
            while ((node = walker.nextNode())) {
                const idx = (node.nodeValue || '').indexOf(marker);
                if (idx >= 0) return {node, idx};
            }
            return null;
        }

        const editables = Array.from(document.querySelectorAll('[contenteditable="true"], [contenteditable=""]'));
        for (const ed of editables) {
            if (bad(ed)) continue;
            if (!visible(ed)) continue;

            const found = findTextNode(ed);
            if (!found) continue;

            const node = found.node;
            const idx = found.idx;
            const range = document.createRange();
            range.setStart(node, idx);
            range.setEnd(node, idx + marker.length);

            ed.focus();
            const sel = window.getSelection();
            sel.removeAllRanges();
            sel.addRange(range);

            try {
                const parent = node.parentElement || ed;
                parent.scrollIntoView({block:'center'});
            } catch(e) {}

            ed.dispatchEvent(new Event('focus', {bubbles:true}));
            ed.dispatchEvent(new KeyboardEvent('keyup', {bubbles:true, key:'End'}));

            return {ok:true, marker, len:(ed.innerText || ed.textContent || '').length};
        }
        return {ok:false, marker};
    """

    driver.switch_to.default_content()
    try:
        result = driver.execute_script(js, marker)
        if result and result.get("ok"):
            return True
    except Exception:
        pass

    try:
        for iframe in driver.find_elements(By.TAG_NAME, "iframe"):
            try:
                driver.switch_to.frame(iframe)
                result = driver.execute_script(js, marker)
                driver.switch_to.default_content()
                if result and result.get("ok"):
                    return True
            except Exception:
                driver.switch_to.default_content()
    except Exception:
        pass

    driver.switch_to.default_content()
    return False


def get_basic_editor_image_srcs(driver):
    """기본모드 본문 에디터 안의 이미지 src 목록을 main/iframe에서 수집한다."""
    js = """
        function bad(el) {
            const id = (el.id || '').toLowerCase();
            const ph = (el.getAttribute('placeholder') || '').toLowerCase();
            const cls = (el.className || '').toString().toLowerCase();
            if (id.includes('post-title') || id.includes('title')) return true;
            if (id.includes('tag') || ph.includes('태그') || ph.includes('제목')) return true;
            if (cls.includes('tag')) return true;
            return false;
        }
        function visible(el) {
            const r = el.getBoundingClientRect();
            return r.width > 0 && r.height > 0;
        }
        const urls = [];
        for (const ed of Array.from(document.querySelectorAll('[contenteditable="true"], [contenteditable=""]'))) {
            if (bad(ed)) continue;
            if (!visible(ed)) continue;
            for (const img of Array.from(ed.querySelectorAll('img'))) {
                const src = img.src || img.getAttribute('src') || '';
                if (!src) continue;
                if (src.startsWith('data:')) continue;
                urls.push(src);
            }
        }
        return urls;
    """
    urls = []
    driver.switch_to.default_content()
    try:
        urls.extend(driver.execute_script(js) or [])
    except Exception:
        pass
    try:
        for iframe in driver.find_elements(By.TAG_NAME, "iframe"):
            try:
                driver.switch_to.frame(iframe)
                urls.extend(driver.execute_script(js) or [])
                driver.switch_to.default_content()
            except Exception:
                driver.switch_to.default_content()
    except Exception:
        pass
    driver.switch_to.default_content()
    return list(dict.fromkeys(urls))


def relocate_uploaded_image_to_marker(driver, marker_index, before_srcs=None):
    """
    티스토리 툴바 업로드로 삽입된 최신 이미지를 자리표시자 위치로 이동한다.
    업로드가 커서 위치가 아니라 글 맨 아래로 들어가는 경우를 보정한다.
    """
    marker = f"__TSTORY_BODY_IMAGE_{marker_index}__"
    before_srcs = set(before_srcs or [])

    js = """
        const marker = arguments[0];
        const before = new Set(arguments[1] || []);

        function bad(el) {
            const id = (el.id || '').toLowerCase();
            const ph = (el.getAttribute('placeholder') || '').toLowerCase();
            const cls = (el.className || '').toString().toLowerCase();
            if (id.includes('post-title') || id.includes('title')) return true;
            if (id.includes('tag') || ph.includes('태그') || ph.includes('제목')) return true;
            if (cls.includes('tag')) return true;
            return false;
        }
        function visible(el) {
            const r = el.getBoundingClientRect();
            return r.width > 0 && r.height > 0;
        }
        function findMarkerTextNode(root) {
            const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
            let node;
            while ((node = walker.nextNode())) {
                const idx = (node.nodeValue || '').indexOf(marker);
                if (idx >= 0) return {node, idx};
            }
            return null;
        }
        function cleanupEmpty(node) {
            let cur = node;
            for (let i = 0; i < 4 && cur && cur.parentNode; i++) {
                const parent = cur.parentNode;
                if (cur.nodeType === 1) {
                    const text = (cur.innerText || cur.textContent || '').trim();
                    if (!text && !cur.querySelector('img')) {
                        parent.removeChild(cur);
                        cur = parent;
                        continue;
                    }
                }
                break;
            }
        }
        function fire(ed) {
            ed.dispatchEvent(new Event('input', {bubbles:true}));
            ed.dispatchEvent(new Event('change', {bubbles:true}));
            ed.dispatchEvent(new KeyboardEvent('keyup', {bubbles:true, key:'End'}));
            ed.dispatchEvent(new FocusEvent('blur', {bubbles:true}));
        }

        const editables = Array.from(document.querySelectorAll('[contenteditable="true"], [contenteditable=""]'));
        for (const ed of editables) {
            if (bad(ed)) continue;
            if (!visible(ed)) continue;

            const found = findMarkerTextNode(ed);
            if (!found) continue;

            const imgs = Array.from(ed.querySelectorAll('img'));
            if (!imgs.length) return {ok:false, reason:'no-img', marker};

            let img = null;
            for (let i = imgs.length - 1; i >= 0; i--) {
                const src = imgs[i].src || imgs[i].getAttribute('src') || '';
                if (src && !src.startsWith('data:') && !before.has(src)) {
                    img = imgs[i];
                    break;
                }
            }
            if (!img) img = imgs[imgs.length - 1];

            const src = img.src || img.getAttribute('src') || '';
            const clone = img.cloneNode(true);
            clone.removeAttribute('data-mce-selected');
            clone.removeAttribute('data-selected');
            clone.style.maxWidth = clone.style.maxWidth || '100%';
            clone.style.height = clone.style.height || 'auto';

            const wrapper = document.createElement('p');
            wrapper.setAttribute('data-tstory-inserted-body-image', marker);
            wrapper.style.textAlign = 'center';
            wrapper.appendChild(clone);

            // 원래 업로드로 생긴 이미지 제거. figure/p 안에 이미지 하나뿐이면 wrapper째 제거.
            const imgParent = img.parentNode;
            try {
                if (imgParent && imgParent !== ed) {
                    const parentText = (imgParent.innerText || imgParent.textContent || '').trim();
                    const parentImgs = imgParent.querySelectorAll ? imgParent.querySelectorAll('img').length : 0;
                    if (!parentText && parentImgs <= 1) {
                        imgParent.parentNode && imgParent.parentNode.removeChild(imgParent);
                    } else {
                        img.parentNode && img.parentNode.removeChild(img);
                    }
                } else {
                    img.parentNode && img.parentNode.removeChild(img);
                }
            } catch(e) {
                try { img.parentNode && img.parentNode.removeChild(img); } catch(e2) {}
            }

            // marker 텍스트를 이미지 wrapper로 교체
            const node = found.node;
            const idx = found.idx;
            const text = node.nodeValue || '';
            const beforeText = text.slice(0, idx);
            const afterText = text.slice(idx + marker.length);
            const parent = node.parentNode;
            if (!parent) return {ok:false, reason:'marker-parent-missing', marker};

            if (beforeText) parent.insertBefore(document.createTextNode(beforeText), node);
            parent.insertBefore(wrapper, node);
            if (afterText) parent.insertBefore(document.createTextNode(afterText), node);
            parent.removeChild(node);

            // marker용 p가 비었으면 정리
            cleanupEmpty(parent);

            try { wrapper.scrollIntoView({block:'center'}); } catch(e) {}
            fire(ed);

            return {ok:true, src, marker, imgCount: ed.querySelectorAll('img').length};
        }
        return {ok:false, reason:'marker-not-found', marker};
    """

    driver.switch_to.default_content()
    try:
        result = driver.execute_script(js, marker, list(before_srcs))
        if result and result.get("ok"):
            return True, result
    except Exception:
        pass

    try:
        for iframe in driver.find_elements(By.TAG_NAME, "iframe"):
            try:
                driver.switch_to.frame(iframe)
                result = driver.execute_script(js, marker, list(before_srcs))
                driver.switch_to.default_content()
                if result and result.get("ok"):
                    return True, result
            except Exception:
                driver.switch_to.default_content()
    except Exception:
        pass

    driver.switch_to.default_content()
    return False, {"ok": False, "reason": "relocate-failed", "marker": marker}


def remove_body_image_marker_if_left(driver, marker_index):
    """업로드 후 남아 있는 자리표시자 텍스트만 정리한다."""
    marker = f"__TSTORY_BODY_IMAGE_{marker_index}__"
    js = """
        const marker = arguments[0];
        let changed = 0;
        function fire(ed) {
            ed.dispatchEvent(new Event('input', {bubbles:true}));
            ed.dispatchEvent(new Event('change', {bubbles:true}));
        }
        for (const ed of Array.from(document.querySelectorAll('[contenteditable="true"], [contenteditable=""]'))) {
            const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT, null);
            let node;
            const targets = [];
            while ((node = walker.nextNode())) {
                if ((node.nodeValue || '').includes(marker)) targets.push(node);
            }
            for (const n of targets) {
                n.nodeValue = (n.nodeValue || '').replace(marker, '');
                changed++;
            }
            if (changed) fire(ed);
        }
        return changed;
    """
    total = 0
    driver.switch_to.default_content()
    try:
        total += int(driver.execute_script(js, marker) or 0)
    except Exception:
        pass
    try:
        for iframe in driver.find_elements(By.TAG_NAME, "iframe"):
            try:
                driver.switch_to.frame(iframe)
                total += int(driver.execute_script(js, marker) or 0)
                driver.switch_to.default_content()
            except Exception:
                driver.switch_to.default_content()
    except Exception:
        pass
    driver.switch_to.default_content()
    return total


def verify_body_image_markers_before_upload(driver, expected_count):
    """Ensure marker placeholders exist before any toolbar image upload starts."""
    if not expected_count:
        return True

    js = r"""
        function visible(el) {
            const r = el.getBoundingClientRect();
            return r.width > 0 && r.height > 0;
        }
        function countMarkers(doc) {
            const roots = Array.from(doc.querySelectorAll('[contenteditable="true"], [contenteditable=""], body'))
                .filter(el => visible(el));
            let text = '';
            for (const root of roots) text += '\n' + (root.innerText || root.textContent || '');
            const found = text.match(/__TSTORY_BODY_IMAGE_\d+__/g) || [];
            return {count: found.length, markers: Array.from(new Set(found)).sort()};
        }
        return countMarkers(document);
    """

    driver.switch_to.default_content()
    best = {"count": 0, "markers": []}

    try:
        info = driver.execute_script(js) or {}
        if int(info.get("count") or 0) > best["count"]:
            best = info
    except Exception:
        pass

    try:
        for iframe in driver.find_elements(By.TAG_NAME, "iframe"):
            try:
                driver.switch_to.frame(iframe)
                info = driver.execute_script(js) or {}
                driver.switch_to.default_content()
                if int(info.get("count") or 0) > best["count"]:
                    best = info
            except Exception:
                driver.switch_to.default_content()
    except Exception:
        pass

    driver.switch_to.default_content()
    print("본문 이미지 marker 업로드 전 확인:", best)
    return int(best.get("count") or 0) >= int(expected_count)


def insert_saved_body_images_in_basic_mode(driver, image_paths):
    """
    HTML 텍스트 입력 및 기본모드 전환이 끝난 뒤,
    저장된 본문 이미지를 티스토리 기본모드 툴바로 순서대로 삽입한다.

    v5 핵심:
    - HTML에서 이미지를 삭제할 때 남겨둔 marker 위치를 매번 다시 찾는다.
    - 업로드가 글 끝으로 들어가도, 업로드된 최신 이미지를 marker 위치로 이동한다.
    - 이전 file input을 재사용하지 않고 매 이미지마다 첨부→사진 메뉴를 새로 연다.
    """
    raw_valid_paths = [p for p in (image_paths or []) if p and os.path.exists(p)]
    valid_paths = []
    for p in raw_valid_paths:
        wp = ensure_body_upload_path_is_webp(p)
        if wp and os.path.exists(wp):
            valid_paths.append(wp)

    # 안전장치: WebP 모드에서는 실제 업로드 파일 확장자가 전부 .webp인지 확인
    if CONVERT_BODY_IMAGES_TO_WEBP:
        non_webp = [p for p in valid_paths if not str(p).lower().endswith(".webp")]
        if non_webp:
            print("본문 이미지 WebP 아닌 파일 감지 - 업로드 제외:", non_webp)
            valid_paths = [p for p in valid_paths if str(p).lower().endswith(".webp")]

    if not valid_paths:
        print("기본모드 삽입할 본문 이미지 없음")
        return 0

    driver.switch_to.default_content()
    if not ensure_basic_mode(driver):
        print("기본모드 자동 확인 실패 - 이미지 삽입은 계속 시도")

    inserted = 0

    for idx, image_path in enumerate(valid_paths, start=1):
        try:
            driver.switch_to.default_content()
            close_editor_image_overlay(driver)
            time.sleep(0.2)

            marker_focused = focus_basic_editor_marker(driver, idx)
            if marker_focused:
                print(f"본문 이미지 marker 위치 선택: {idx}/{len(valid_paths)}")
            else:
                print(f"본문 이미지 marker 못찾음 - 글 끝에 삽입 fallback: {idx}/{len(valid_paths)}")
                focus_basic_editor_end(driver)

            before_srcs = get_basic_editor_image_srcs(driver)
            before_count = count_basic_editor_images(driver)

            # 중요: 이전 업로드 input을 재사용하지 않고 새로 첨부→사진을 연다.
            prepare_file_upload_automation(driver, image_path)
            inputs = find_editor_image_file_inputs(driver, prefer_existing=False)
            if not inputs:
                print("기본모드 이미지 input 직접 발견 실패 - iframe/숨은 input까지 재탐색:", image_path)

            uploaded = send_image_path_to_file_input_anywhere(driver, image_path, preferred_inputs=inputs)

            if not uploaded:
                print("기본모드 이미지 파일 전송 실패:", image_path)
                dump_image_upload_debug(driver, reason="file_input_send_failed")
                continue

            # 업로드 완료 대기: 이미지 수 또는 새 src 감지
            upload_detected = False
            start = time.time()
            while time.time() - start < 30:
                after_srcs = get_basic_editor_image_srcs(driver)
                after_count = count_basic_editor_images(driver)
                new_srcs = [u for u in after_srcs if u not in before_srcs]
                if new_srcs or after_count > before_count:
                    upload_detected = True
                    break
                time.sleep(0.35)

            if not upload_detected:
                print("기본모드 이미지 업로드 DOM 감지 실패:", image_path)
                dump_image_upload_debug(driver, reason="upload_dom_not_detected")
                continue

            # 업로드가 글 끝에 들어가도 marker 자리로 이동한다.
            relocated, relocate_info = relocate_uploaded_image_to_marker(driver, idx, before_srcs=before_srcs)
            if relocated:
                inserted += 1
                print(f"기본모드 본문 이미지 marker 위치 삽입 완료: {idx}/{len(valid_paths)} → {image_path}")
            else:
                # marker가 사라졌거나 이미 해당 위치에 들어간 경우: marker만 정리하고 성공으로 인정
                removed = remove_body_image_marker_if_left(driver, idx)
                after_count = count_basic_editor_images(driver)
                if after_count > before_count:
                    inserted += 1
                    print(f"기본모드 본문 이미지 삽입 완료(marker 이동 생략): {idx}/{len(valid_paths)} / marker정리={removed}")
                else:
                    print("기본모드 이미지 marker 이동 실패:", relocate_info)

            close_editor_image_overlay(driver)
            time.sleep(0.4)

        except Exception as e:
            driver.switch_to.default_content()
            print("기본모드 이미지 삽입 예외:", str(e)[:120])
            dump_image_upload_debug(driver, reason="insert_exception")

    print(f"기본모드 본문 이미지 삽입 결과: {inserted}/{len(valid_paths)}개")
    return inserted


def build_html_with_uploaded_body_image_urls(html_text, image_urls):
    """Replace body image markers with uploaded Tistory CDN image URLs."""
    if not html_text or not image_urls:
        return html_text

    result = str(html_text)

    for idx, url in enumerate(image_urls, start=1):
        if not url:
            continue

        marker = f"__TSTORY_BODY_IMAGE_{idx}__"
        safe_url = html_lib.escape(str(url), quote=True)
        image_html = (
            f'\n<p data-tstory-body-image-slot="{idx}" style="text-align:center;">'
            f'<img src="{safe_url}" alt="" style="max-width:100%;height:auto;"></p>\n'
        )

        paragraph_pattern = (
            r'<p\b[^>]*data-tstory-body-image-slot\s*=\s*["\']?'
            + re.escape(str(idx))
            + r'["\']?[^>]*>[\s\S]*?'
            + re.escape(marker)
            + r'[\s\S]*?</p>'
        )
        result, count = re.subn(
            paragraph_pattern,
            image_html,
            result,
            count=1,
            flags=re.IGNORECASE,
        )

        if count == 0 and marker in result:
            result = result.replace(marker, image_html, 1)

    return result


def meaningful_text_from_htmlish(value):
    """Return readable article text, ignoring tags and Tistory image embeds."""
    text = str(value or "")
    text = re.sub(r"\[##_[\s\S]*?_##\]", " ", text)
    text = re.sub(r"\[##_Image[\s\S]*?(?=<|\n|$)", " ", text)
    text = re.sub(r"\[##_Image[^\]]*", " ", text)
    text = re.sub(r"__TSTORY_BODY_IMAGE_\d+__", " ", text)
    try:
        text = BeautifulSoup(text, "lxml").get_text(" ")
    except Exception:
        text = re.sub(r"<[^>]+>", " ", text)
    text = re.sub(r"\[##_[\s\S]*?_##\]", " ", text)
    text = re.sub(r"\[##_Image[\s\S]*?(?=\s|$)", " ", text)
    text = re.sub(r"https?://\S+", " ", text)
    text = re.sub(r"\b(?:credential|expires|allow_ip|allow_referer|img\.webp|kage@[A-Za-z0-9/_-]+)\b", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def looks_like_image_only_body(info, meaningful_text):
    raw = " ".join(str((info or {}).get(k, "")) for k in ("text", "meaningful"))
    lower = raw.lower()
    if "[##_image" in lower:
        return True
    if "credential=" in lower and "img.webp" in lower and len(meaningful_text) < 1200:
        return True
    if "allow_referer" in lower and len(meaningful_text) < 1200:
        return True
    return False


def verify_body_layout_before_publish(driver, min_text_before_first_image=80):
    """Fail fast when the editor still looks image-first or marker-only."""
    driver.switch_to.default_content()
    script = r"""
        function textOf(el) {
            return (el && (el.innerText || el.textContent) || '').replace(/\s+/g, ' ').trim();
        }
        function inspectDoc(doc, where) {
            const root =
                doc.querySelector('[contenteditable="true"]') ||
                doc.querySelector('.tt_article_useless_p_margin') ||
                doc.querySelector('.contents_style') ||
                doc.body;
            if (!root) return null;

            const walker = doc.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
            let beforeFirstImage = '';
            let seenImage = false;
            let firstMeaningful = null;
            let firstMeaningfulKind = '';
            let imgCount = 0;
            let markerCount = 0;

            while (walker.nextNode()) {
                const node = walker.currentNode;
                if (node.nodeType === Node.ELEMENT_NODE) {
                    const tag = (node.tagName || '').toLowerCase();
                    if (tag === 'img') {
                        imgCount += 1;
                        if (!firstMeaningful) {
                            firstMeaningful = node;
                            firstMeaningfulKind = 'img';
                        }
                        seenImage = true;
                    }
                    continue;
                }

                const txt = (node.nodeValue || '').replace(/\s+/g, ' ').trim();
                if (!txt) continue;
                const markers = txt.match(/__TSTORY_BODY_IMAGE_\d+__/g);
                if (markers) markerCount += markers.length;
                const cleaned = txt.replace(/__TSTORY_BODY_IMAGE_\d+__/g, '').trim();
                if (!cleaned) continue;

                if (!firstMeaningful) {
                    firstMeaningful = node;
                    firstMeaningfulKind = 'text';
                }
                if (!seenImage) beforeFirstImage += cleaned + ' ';
            }

            return {
                where,
                textLen: textOf(root).length,
                imgCount,
                markerCount,
                beforeFirstImageLen: beforeFirstImage.trim().length,
                firstMeaningfulKind,
                firstText: textOf(root).slice(0, 220)
            };
        }

        const docs = [{doc: document, where: 'main'}];
        for (const frame of Array.from(document.querySelectorAll('iframe'))) {
            try {
                if (frame.contentDocument) docs.push({doc: frame.contentDocument, where: 'iframe'});
            } catch(e) {}
        }
        let best = null;
        for (const item of docs) {
            const info = inspectDoc(item.doc, item.where);
            if (!info) continue;
            if (!best || info.textLen > best.textLen || info.imgCount > best.imgCount) best = info;
        }
        return best || {ok:false, reason:'editor-not-found'};
    """
    try:
        info = driver.execute_script(script) or {}
    except Exception as e:
        print("본문 배치 확인 실패:", str(e)[:120])
        return False

    print("본문 배치 최종 확인:", info)
    if info.get("markerCount", 0):
        return False
    if info.get("imgCount", 0) and info.get("firstMeaningfulKind") == "img":
        return False
    if info.get("imgCount", 0) and int(info.get("beforeFirstImageLen") or 0) < min_text_before_first_image:
        return False
    return True


def verify_body_inserted_before_publish(
    driver,
    min_len=200,
    min_text_len=800,
    allow_hidden_codemirror=False,
    expected_html=None,
):
    """
    발행 레이어 열기 전에 본문이 실제 에디터에 들어갔는지 확인.
    기본모드 iframe 본문까지 확인하고, 숨은 CodeMirror의 오래된 값은 제외한다.
    """
    script = r"""
        function isBad(el) {
            const id = (el.id || '').toLowerCase();
            const name = (el.name || '').toLowerCase();
            const ph = (el.getAttribute('placeholder') || '').toLowerCase();
            const cls = (el.className || '').toString().toLowerCase();
            if (id.includes('post-title') || id.includes('title')) return true;
            if (id.includes('tag') || name.includes('tag') || ph.includes('태그')) return true;
            if (id.includes('urlpublish') || id.includes('url') || name.includes('url')) return true;
            if (ph.includes('제목')) return true;
            if (cls.includes('tag')) return true;
            return false;
        }
        function visible(el) {
            const r = el.getBoundingClientRect();
            const st = window.getComputedStyle(el);
            return r.width > 0 && r.height > 0 && st.display !== 'none' && st.visibility !== 'hidden';
        }
        function meaningful(raw, html) {
            let source = String(html || raw || '');
            source = source.replace(new RegExp("\\[##_[\\s\\S]*?_##\\]", "g"), ' ');
            source = source.replace(new RegExp("\\[##_Image[\\s\\S]*?(?=<|\\n|$)", "g"), ' ');
            source = source.replace(new RegExp("\\[##_Image[^\\]]*", "g"), ' ');
            source = source.replace(new RegExp("__TSTORY_BODY_IMAGE_\\d+__", "g"), ' ');
            source = source.replace(new RegExp("<script[\\s\\S]*?<\\/script>", "gi"), ' ');
            source = source.replace(new RegExp("<style[\\s\\S]*?<\\/style>", "gi"), ' ');
            source = source.replace(new RegExp("<head[\\s\\S]*?<\\/head>", "gi"), ' ');
            const div = document.createElement('div');
            div.innerHTML = source;
            let text = div.innerText || div.textContent || source;
            text = String(text || '').replace(new RegExp("\\[##_[\\s\\S]*?_##\\]", "g"), ' ');
            text = text.replace(new RegExp("\\[##_Image[\\s\\S]*?(?=\\s|$)", "g"), ' ');
            text = String(text || '').replace(new RegExp("https?:\\/\\/\\S+", "g"), ' ');
            text = text.replace(new RegExp("\\b(?:credential|expires|allow_ip|allow_referer|img\\.webp|kage@[A-Za-z0-9/_-]+)\\b", "gi"), ' ');
            text = text.replace(new RegExp("\\s+", "g"), ' ').trim();
            return text;
        }

        let best = {len:0, text:'', htmlLen:0, textLen:0, meaningful:'', meaningfulFull:'', type:'', visible:false};

        for (const el of Array.from(document.querySelectorAll('[contenteditable="true"], [contenteditable=""], textarea'))) {
            try {
                if (isBad(el) || !visible(el)) continue;
                const v = el.value || el.innerText || el.textContent || '';
                const html = el.innerHTML || '';
                const mt = meaningful(v, html);
                if (mt.length > best.textLen || (mt.length === best.textLen && html.length > best.htmlLen)) {
                    best = {len:(v || html).trim().length, text:(v || html).slice(0,500), htmlLen:html.length, textLen:mt.length, meaningful:mt.slice(0,200), meaningfulFull:mt.slice(0,50000), type:el.tagName, visible:true};
                }
            } catch(e) {}
        }

        // HTML 모드에서 실제로 보이는 CodeMirror만 후보로 쓴다.
        const allowHiddenCodeMirror = arguments[0] === true;

        for (const el of Array.from(document.querySelectorAll('.CodeMirror'))) {
            try {
                if (!el.CodeMirror) continue;
                const isVisible = visible(el);
                if (!allowHiddenCodeMirror && !isVisible) continue;
                const v = el.CodeMirror.getValue() || '';
                const mt = meaningful(v, v);
                if (mt.length > best.textLen || (mt.length === best.textLen && v.trim().length > best.len)) {
                    best = {len:v.trim().length, text:v.slice(0,500), htmlLen:v.length, textLen:mt.length, meaningful:mt.slice(0,200), meaningfulFull:mt.slice(0,50000), type:'CodeMirror', visible:isVisible};
                }
            } catch(e) {}
        }
        return best;
    """

    candidates = []
    driver.switch_to.default_content()

    try:
        candidates.append(driver.execute_script(script, bool(allow_hidden_codemirror)) or {})
    except Exception as e:
        print("본문 최종 확인 메인 예외:", str(e)[:100])

    try:
        for iframe in driver.find_elements(By.TAG_NAME, "iframe"):
            try:
                driver.switch_to.default_content()
                driver.switch_to.frame(iframe)
                info = driver.execute_script(script, bool(allow_hidden_codemirror)) or {}
                info["where"] = "iframe"
                candidates.append(info)
            except Exception:
                pass
            finally:
                driver.switch_to.default_content()
    except Exception as e:
        print("본문 최종 확인 iframe 예외:", str(e)[:100])

    try:
        best_info = {}
        best_text_len = -1
        best_py_text = ""

        # In basic mode, prefer the visible contenteditable body. A hidden
        # CodeMirror can contain an older HTML-mode snapshot and must not win.
        visible_candidates = [
            info for info in candidates
            if (info or {}).get("visible") and (info or {}).get("type") != "CodeMirror"
        ]
        candidates_to_check = visible_candidates or candidates

        for info in candidates_to_check:
            py_meaningful = meaningful_text_from_htmlish(
                ((info or {}).get("meaningfulFull") or "")
                or ((info or {}).get("text") or "")
            )
            js_text_length = int((info or {}).get("textLen", 0) or 0)
            text_length = min(js_text_length, len(py_meaningful)) if py_meaningful else 0
            if text_length > best_text_len:
                best_text_len = text_length
                best_info = info or {}
                best_py_text = py_meaningful

        length = int((best_info or {}).get("len", 0) or 0)
        if best_info is not None:
            best_info["pyTextLen"] = best_text_len
            best_info["pyMeaningful"] = best_py_text[:200]
        print(
            "본문 최종 입력 확인:",
            f"len={length}, textLen={best_text_len}, "
            f"htmlLen={int((best_info or {}).get('htmlLen', 0) or 0)}, "
            f"type={(best_info or {}).get('type', '')}, "
            f"where={(best_info or {}).get('where', 'main')}"
        )

        integrity_ok = True
        if expected_html:
            expected_text = meaningful_text_from_htmlish(expected_html)
            actual_text = meaningful_text_from_htmlish(best_py_text)
            expected_compact = re.sub(r"[^0-9A-Za-z가-힣]+", "", expected_text)
            actual_compact = re.sub(r"[^0-9A-Za-z가-힣]+", "", actual_text)
            ratio = (len(actual_compact) / len(expected_compact)) if expected_compact else 1.0

            # Tistory changes whitespace, punctuation and trailing hashtag markup while
            # switching modes. Check several prose fragments near the end instead of
            # requiring one exact final 80-character match.
            tail_zone = expected_compact[-700:]
            tail_anchors = []
            anchor_size = 36
            if tail_zone:
                for end in range(len(tail_zone), 0, -90):
                    start = max(0, end - anchor_size)
                    anchor = tail_zone[start:end]
                    if len(anchor) >= 24 and anchor not in tail_anchors:
                        tail_anchors.append(anchor)
                    if len(tail_anchors) >= 6:
                        break

            matched_anchors = [anchor for anchor in tail_anchors if anchor in actual_compact]
            recent_anchors = tail_anchors[:2]
            matched_recent = [anchor for anchor in recent_anchors if anchor in actual_compact]
            anchor_ratio = len(matched_anchors) / len(tail_anchors) if tail_anchors else 1.0
            tail_ok = (
                not tail_anchors
                or bool(matched_recent)
                or (ratio >= 0.985 and anchor_ratio >= 0.80)
            )
            integrity_ok = ratio >= 0.90 and tail_ok
            print(
                "본문 원본 일치 확인:",
                f"expected={len(expected_compact)}, actual={len(actual_compact)}, "
                f"ratio={ratio:.3f}, tail={tail_ok}, "
                f"tailAnchors={len(matched_anchors)}/{len(tail_anchors)}, "
                f"recent={len(matched_recent)}/{len(recent_anchors)}, "
                f"anchorRatio={anchor_ratio:.3f}"
            )

        length_ok = length >= min_len
        text_ok = best_text_len >= min_text_len
        image_only = looks_like_image_only_body(best_info, best_py_text)
        if length_ok and text_ok and not image_only and integrity_ok:
            return True

        print(
            "본문 입력 검사 실패 상세:",
            f"length_ok={length_ok}, text_ok={text_ok}, "
            f"image_only={image_only}, integrity_ok={integrity_ok}"
        )

    except Exception as e:
        print("본문 최종 확인 예외:", str(e)[:120])

    try:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        html_name = f"debug_body_check_failed_{stamp}.html"
        txt_name = f"debug_body_check_failed_{stamp}.txt"
        page_source = driver.page_source
        save_debug_text(html_name, page_source)
        save_debug_text(
            txt_name,
            "\n".join([
                f"time={datetime.now().isoformat(timespec='seconds')}",
                f"url={getattr(driver, 'current_url', '')}",
                f"length={locals().get('length', 0)}",
                f"textLen={locals().get('best_text_len', 0)}",
                f"length_ok={locals().get('length_ok', False)}",
                f"text_ok={locals().get('text_ok', False)}",
                f"image_only={locals().get('image_only', False)}",
                f"integrity_ok={locals().get('integrity_ok', False)}",
                f"expected_len={len(locals().get('expected_compact', ''))}",
                f"actual_len={len(locals().get('actual_compact', ''))}",
                f"ratio={locals().get('ratio', 0):.3f}",
                f"tail_ok={locals().get('tail_ok', False)}",
                f"matched_anchors={len(locals().get('matched_anchors', []))}",
                f"tail_anchors={len(locals().get('tail_anchors', []))}",
            ]),
        )
    except Exception as e:
        print("본문 검사 디버그 생성 실패:", str(e)[:200])

    return False


def detect_literal_html_tags_in_basic_body(driver):
    """
    기본모드의 실제 본문 영역에 <p>, <h2> 같은 HTML 태그가 글자로 보이면
    HTML 입력이 렌더링되지 않고 텍스트로 붙은 상태로 본다.
    HTML 모드 CodeMirror에 보이는 태그는 정상이라 검사 대상에서 제외한다.
    """
    script = r"""
        function visible(el) {
            const r = el.getBoundingClientRect();
            const st = window.getComputedStyle(el);
            return r.width > 0 && r.height > 0 && st.display !== 'none' && st.visibility !== 'hidden';
        }
        function bad(el) {
            const id = (el.id || '').toLowerCase();
            const name = (el.getAttribute('name') || '').toLowerCase();
            const ph = (el.getAttribute('placeholder') || '').toLowerCase();
            const cls = (el.className || '').toString().toLowerCase();
            if (id.includes('post-title') || id.includes('title')) return true;
            if (id.includes('tag') || name.includes('tag') || ph.includes('태그') || cls.includes('tag')) return true;
            if (id.includes('urlpublish') || id.includes('url') || name.includes('url')) return true;
            if (cls.includes('codemirror') || cls.includes('cm-')) return true;
            return false;
        }
        const literalTag = /<\/?(?:!doctype|html|head|body|main|article|section|div|p|br|h[1-6]|span|strong|b|em|i|ul|ol|li|table|thead|tbody|tr|td|th|img|figure|figcaption|style|script|meta|link)\b[^>]*>/i;
        const literalMarkdownHeading = /(^|\n)\s*#{2,6}\s+\S/g;
        const nodes = Array.from(document.querySelectorAll('[contenteditable="true"], [contenteditable=""], textarea'));
        let best = {found:false, sample:'', textLen:0, htmlLen:0, type:'', where:'main'};
        for (const el of nodes) {
            try {
                if (!visible(el) || bad(el)) continue;
                const text = (el.value || el.innerText || el.textContent || '').trim();
                const html = (el.innerHTML || '').trim();
                if (text.length > best.textLen) {
                    best = {found:false, sample:text.slice(0,300), textLen:text.length, htmlLen:html.length, type:el.tagName, where:'main'};
                }
                if (literalTag.test(text)) {
                    return {found:true, sample:text.slice(0,500), textLen:text.length, htmlLen:html.length, type:el.tagName, where:'main'};
                }
                const mdMatches = text.match(literalMarkdownHeading) || [];
                if (mdMatches.length >= 3) {
                    return {found:true, reason:'literal_markdown_heading', sample:text.slice(0,500), textLen:text.length, htmlLen:html.length, type:el.tagName, where:'main'};
                }
            } catch(e) {}
        }
        return best;
    """

    findings = []
    driver.switch_to.default_content()

    try:
        info = driver.execute_script(script) or {}
        findings.append(info)
        if info.get("found"):
            return info
    except Exception as e:
        print("HTML 태그 텍스트 노출 검사 메인 예외:", str(e)[:100])

    try:
        for iframe in driver.find_elements(By.TAG_NAME, "iframe"):
            try:
                driver.switch_to.default_content()
                driver.switch_to.frame(iframe)
                info = driver.execute_script(script) or {}
                info["where"] = "iframe"
                findings.append(info)
                if info.get("found"):
                    driver.switch_to.default_content()
                    return info
            except Exception:
                pass
            finally:
                driver.switch_to.default_content()
    except Exception as e:
        print("HTML 태그 텍스트 노출 검사 iframe 예외:", str(e)[:100])

    return {"found": False, "checked": len(findings)}


def verify_body_rendered_as_html(driver, context="본문"):
    info = detect_literal_html_tags_in_basic_body(driver)
    if not info or not info.get("found"):
        return True

    sample = str(info.get("sample", "")).replace("\n", " ")[:300]
    print(
        f"{context} HTML 렌더링 실패 감지: "
        f"where={info.get('where')}, type={info.get('type')}, sample={sample}"
    )

    try:
        debug_path = get_debug_path("debug_body_literal_html_text.html")
        with open(debug_path, "w", encoding="utf-8") as f:
            f.write(driver.page_source)
        print("HTML 태그 텍스트 노출 디버그 저장:", debug_path)
    except Exception:
        pass

    return False


def replace_body_base64_images_with_tistory_urls(driver, html_text, title):
    """
    본문 base64 이미지를:
    1) D:/thumb/body에 저장
    2) 티스토리 에디터 이미지 업로드로 업로드
    3) 얻은 URL로 HTML src 교체

    실패한 이미지는 base64 그대로 유지한다.
    """
    if not html_text:
        return html_text

    if not UPLOAD_BODY_IMAGES_TO_TISTORY:
        extract_and_save_body_base64_images(html_text, title)
        print("본문 이미지 티스토리 업로드 비활성화 - base64 유지")
        return html_text

    items = extract_and_save_body_base64_images(html_text, title)

    if not items:
        return html_text

    before_urls = set(get_editor_uploaded_image_urls(driver))
    replaced = 0
    new_html = str(html_text)

    for item in items:
        url = upload_one_body_image_to_tistory(driver, item["path"], before_urls)

        if url:
            before_urls.add(url)
            item["url"] = url
            new_html = new_html.replace(item["data_src"], url, 1)
            replaced += 1
            print("본문 이미지 티스토리 URL 교체:", item["filename"], "→", url[:100])
        else:
            print("본문 이미지 URL 교체 실패 - base64 유지:", item["filename"])

    print(f"본문 이미지 CDN URL 교체 완료: {replaced}/{len(items)}개")

    return new_html


def parse_html(html_path):
    with open(html_path, "r", encoding="utf-8") as f:
        html = f.read()

    soup = BeautifulSoup(html, "lxml")

    title = ""

    if soup.title:
        title = soup.title.text.strip()

    if not title:
        h1 = soup.find("h1")
        if h1:
            title = h1.text.strip()

    if not title:
        title = os.path.basename(html_path).replace(".html", "")

    first_img = None

    for img in soup.find_all("img"):
        src = img.get("src")
        if src and is_usable_thumbnail_src(src):
            first_img = src
            break

    tags_text = extract_tags_from_html(html)

    return title, html, first_img, tags_text


def sanitize_filename(name):
    name = re.sub(r'[\\/:*?"<>|]+', "_", str(name))
    name = name.strip()
    return name[:80] if name else "thumb"


TRANSPARENT_1PX_GIF_B64 = "R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7"
MIN_THUMB_BYTES = 1024


def is_usable_thumbnail_src(src):
    """Reject tracking pixels/placeholders before choosing a representative image."""
    if not src:
        return False

    src_text = str(src).strip()
    if not src_text:
        return False

    lowered = src_text.lower()
    if TRANSPARENT_1PX_GIF_B64.lower() in lowered:
        return False

    if lowered.startswith("data:image/gif") and len(src_text) < 300:
        return False

    return True


def remove_blank_tracking_images_from_html(html_text):
    """Remove hidden 1x1 gif image tags so Tistory cannot pick them as thumbnails."""
    if not html_text:
        return html_text

    pattern = (
        r"\s*<img\b[^>]*"
        + re.escape(TRANSPARENT_1PX_GIF_B64)
        + r"[^>]*>\s*"
    )
    return re.sub(pattern, "\n", str(html_text), flags=re.IGNORECASE | re.DOTALL)


def should_ignore_data_html_file(name):
    """Skip generated/debug helper HTML files so they are never posted."""
    lower = str(name or "").lower()
    ignored_suffixes = (
        "_no_blank.html",
        "_fixed.html",
        "_debug.html",
        ".debug.html",
    )
    if lower.endswith(ignored_suffixes):
        return True
    if lower.startswith(("debug_", "_")):
        return True
    return False


def is_valid_image_file(path, min_bytes=MIN_THUMB_BYTES):
    """Return True only when the file is a non-trivial image Pillow can decode."""
    try:
        if not path or not os.path.exists(path):
            return False
        if os.path.getsize(path) < min_bytes:
            return False
        from PIL import Image
        with Image.open(path) as img:
            img.verify()
        return True
    except Exception:
        return False


def make_thumb_from_html_image(first_img_src, html_folder, title):
    """
    HTML 안 첫 이미지를 대표이미지 파일로 준비한다.

    v15 WebP 고정:
    - CONVERT_THUMB_IMAGE_TO_WEBP=True이면 대표이미지도 D:/thumb/*.webp 로 저장한다.
    - 기존 *.png 대표이미지가 있어도 WebP 파일을 우선 사용한다.
    - 티스토리 대표이미지 업로드에는 WebP 경로만 넘긴다.
    """
    if not first_img_src:
        return None

    os.makedirs(THUMB_DIR, exist_ok=True)
    safe_title = sanitize_filename(title)
    thumb_ext = "webp" if CONVERT_THUMB_IMAGE_TO_WEBP else "png"
    thumb_path = os.path.join(THUMB_DIR, f"{safe_title}.{thumb_ext}")

    try:
        if os.path.exists(thumb_path) and is_valid_image_file(thumb_path):
            print("대표이미지 기존 WebP 파일 사용:" if CONVERT_THUMB_IMAGE_TO_WEBP else "대표이미지 기존 파일 사용:", thumb_path)
            return thumb_path
    except Exception:
        pass

    def save_thumb_bytes(data, src_label=""):
        if not data:
            return None
        if len(data) < MIN_THUMB_BYTES:
            print("대표이미지 원본 데이터가 너무 작아 제외:", src_label, len(data))
            return None
        if CONVERT_THUMB_IMAGE_TO_WEBP:
            save_image_bytes_to_webp_path(
                data,
                thumb_path,
                quality=THUMB_WEBP_QUALITY,
                lossless=THUMB_WEBP_LOSSLESS,
            )
            print("대표이미지 WebP 저장:", thumb_path)
            return thumb_path
        from PIL import Image
        with Image.open(io.BytesIO(data)) as img:
            if img.mode not in ("RGB", "RGBA"):
                img = img.convert("RGBA")
            img.save(thumb_path, "PNG")
        print("대표이미지 저장:", thumb_path)
        return thumb_path

    try:
        src = str(first_img_src).strip()

        # data:image/...;base64,... 형식
        if src.startswith("data:image"):
            if "," in src:
                b64 = src.split(",", 1)[1]
                data = base64.b64decode(re.sub(r"\s+", "", b64))
                return save_thumb_bytes(data, "base64")

        # 순수 base64 문자열처럼 보이는 경우
        if len(src) > 300 and re.fullmatch(r"[A-Za-z0-9+/=\s]+", src):
            data = base64.b64decode(re.sub(r"\s+", "", src))
            return save_thumb_bytes(data, "base64")

        # 웹 이미지
        if src.startswith("http://") or src.startswith("https://"):
            req = urllib.request.Request(src, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=30) as resp:
                data = resp.read()
            return save_thumb_bytes(data, "url")

        # file:/// 경로 처리
        if src.startswith("file://"):
            parsed = urlparse(src)
            local_path = urllib.request.url2pathname(parsed.path)
            if re.match(r"^/[A-Za-z]:", local_path):
                local_path = local_path[1:]
            if os.path.exists(local_path):
                with open(local_path, "rb") as f:
                    return save_thumb_bytes(f.read(), "file")

        # 상대/절대 로컬 경로 처리
        possible_paths = [src]
        if html_folder:
            possible_paths.extend([
                os.path.join(html_folder, src),
                os.path.join(html_folder, os.path.basename(src)),
            ])

        for p in possible_paths:
            if p and os.path.exists(p):
                with open(p, "rb") as f:
                    return save_thumb_bytes(f.read(), "local")

    except Exception as e:
        print("대표이미지 준비/WebP 변환 실패:", str(e)[:160])
        return None

    return None

# =========================================================
# 로그인
# =========================================================


# =========================================================
# 카카오 계정 자동 입력
# =========================================================

def auto_input_kakao_account(driver):

    # =========================
    # 본인 계정으로 수정하세요
    # =========================
    KAKAO_ID = "your_kakao_id"
    KAKAO_PW = "your_kakao_password"

    try:
        id_input = safe_find(driver, [
            '//input[@name="loginId"]',
            '//input[@type="email"]',
            '//input[contains(@placeholder,"아이디")]',
            '//input[contains(@placeholder,"이메일")]'
        ], timeout=2)

        if id_input:
            id_input.click()
            id_input.send_keys(Keys.CONTROL, "a")
            id_input.send_keys(KAKAO_ID)
            print("카카오 아이디 입력")

        pw_input = safe_find(driver, [
            '//input[@name="password"]',
            '//input[@type="password"]',
            '//input[contains(@placeholder,"비밀번호")]'
        ], timeout=2)

        if pw_input:
            pw_input.click()
            pw_input.send_keys(Keys.CONTROL, "a")
            pw_input.send_keys(KAKAO_PW)
            print("카카오 비밀번호 입력")

        time.sleep(1)

        safe_click(driver, [
            '//button[contains(.,"로그인")]',
            '//button[@type="submit"]'
        ], timeout=2)

        print("카카오 로그인 버튼 클릭")
        return True

    except Exception:
        return False



def ensure_tistory_login_with_playwright(target_url, timeout=600):
    """
    Tistory/Kakao login only uses Playwright.
    The rest of this script still reuses the same Chrome profile with Selenium.
    """
    if not target_url:
        return False

    try:
        from playwright.sync_api import sync_playwright
    except Exception as e:
        print("Playwright import 실패 - Selenium 로그인 확인으로 진행합니다:", str(e)[:120])
        return False

    kakao_id = os.environ.get("KAKAO_ID", "").strip()
    kakao_pw = os.environ.get("KAKAO_PW", "").strip()

    def run_once(cleanup_first=False):
        if cleanup_first:
            kill_chrome_and_cleanup_profile()

        print("Playwright로 크롬 로그인 확인 중...")
        with sync_playwright() as p:
            context = p.chromium.launch_persistent_context(
                user_data_dir=CHROME_PROFILE_DIR,
                channel="chrome",
                headless=False,
                viewport=None,
                args=[
                    "--profile-directory=Default",
                    "--start-maximized",
                    "--no-first-run",
                    "--no-default-browser-check",
                    "--disable-popup-blocking",
                    "--disable-notifications",
                ],
            )
            page = context.pages[0] if context.pages else context.new_page()

            try:
                page.goto(target_url, wait_until="domcontentloaded", timeout=45000)
            except Exception:
                page.goto(target_url, wait_until="load", timeout=45000)

            start_time = time.time()

            def inner_text():
                try:
                    return page.locator("body").inner_text(timeout=1000)
                except Exception:
                    return ""

            def is_ready():
                try:
                    current = page.url.lower()
                    text = inner_text()
                    lowered_text = text.lower()

                    if "accounts.kakao" in current:
                        return False

                    # 로그인 완료 후에도 /auth/login?redirectUrl=... 주소가 잠시 남을 수 있다.
                    # 화면에 관리/글쓰기 신호가 보이면 완료로 본다.
                    ready_words = ["글쓰기", "블로그관리", "관리센터", "글 관리", "티스토리 관리센터"]
                    login_words = ["카카오계정으로 로그인", "카카오 계정으로 로그인", "로그인 계정을 선택"]
                    if any(w in text for w in ready_words) and not any(w in text for w in login_words):
                        return True

                    if page.locator('#post-title-inp, textarea[placeholder*="제목"]').count() > 0:
                        return True
                    if "/manage" in current:
                        return True
                    if "tistory.com" in current and "login" not in current and "로그인" not in text:
                        return True
                    return False
                except Exception:
                    return False

            def human_check_visible():
                try:
                    text = inner_text().lower()
                    keys = ["사람", "보안 확인", "보안인증", "captcha", "recaptcha", "로봇", "보안문자"]
                    if any(k.lower() in text for k in keys):
                        return True
                    for fr in page.frames:
                        src = (fr.url or "").lower()
                        if "captcha" in src or "recaptcha" in src:
                            return True
                except Exception:
                    pass
                return False

            def id_pw_visible():
                try:
                    return page.locator('input[type="password"]').count() > 0
                except Exception:
                    return False

            def fill_id_pw_if_possible():
                if not kakao_id or not kakao_pw:
                    return False
                try:
                    id_box = page.locator('input[name="loginId"], input[type="email"], input[placeholder*="아이디"], input[placeholder*="메일"]').first
                    pw_box = page.locator('input[name="password"], input[type="password"], input[placeholder*="비밀번호"]').first
                    if id_box.count() == 0 or pw_box.count() == 0:
                        return False
                    id_box.click(timeout=1500)
                    id_box.fill(kakao_id)
                    pw_box.click(timeout=1500)
                    pw_box.fill(kakao_pw)
                    page.locator('button[type="submit"], button:has-text("로그인")').first.click(timeout=3000)
                    print("Playwright 카카오 ID/PW 입력 완료")
                    return True
                except Exception:
                    return False

            def fast_click_login():
                if human_check_visible():
                    return False
                current = page.url.lower()
                text = inner_text()
                login_signals = [
                    "accounts.kakao",
                    "/auth/login",
                    "카카오계정으로 로그인",
                    "카카오 계정으로 로그인",
                    "로그인 계정을 선택",
                    "계정을 선택하세요",
                ]
                if not any(s.lower() in current or s.lower() in text.lower() for s in login_signals):
                    return False
                try:
                    clicked = page.evaluate("""
                        () => {
                            const texts = [
                                '카카오톡 계정으로 로그인',
                                '카카오계정으로 로그인',
                                '카카오 계정으로 로그인',
                                '카카오톡으로 로그인',
                                '카카오로 로그인',
                                '로그인 계정을 선택하세요',
                                '계정을 선택하세요',
                                '계속',
                                '시작하기'
                            ];
                            function visible(el) {
                                const r = el.getBoundingClientRect();
                                return r.width > 0 && r.height > 0;
                            }
                            function bad(t) {
                                return t.includes('다른 계정') || t.includes('계정 추가') || t.includes('취소');
                            }
                            const els = Array.from(document.querySelectorAll('button,a,div[role="button"],li,span,div'));
                            const candidates = [];
                            for (const el of els) {
                                const t = (el.innerText || el.textContent || '').trim();
                                const r = el.getBoundingClientRect();
                                if (!t || !visible(el) || r.width > 900 || r.height > 260 || bad(t)) continue;
                                const hasEmail = t.includes('@');
                                const known = /imbliss|song/i.test(t);
                                const match = texts.some(x => t.includes(x));
                                if (hasEmail || known || match) {
                                    candidates.push({
                                        el, text: t,
                                        score: (hasEmail ? 0 : 10) + (known ? 0 : 5) + (match ? 0 : 20),
                                        area: r.width * r.height,
                                        y: r.y
                                    });
                                }
                            }
                            candidates.sort((a, b) => a.score - b.score || a.y - b.y || a.area - b.area);
                            for (const item of candidates) {
                                try {
                                    item.el.scrollIntoView({block:'center'});
                                    item.el.click();
                                    return item.text;
                                } catch(e) {}
                            }
                            return '';
                        }
                    """)
                    if clicked:
                        print("Playwright 로그인 자동 클릭:", str(clicked).replace("\n", " ")[:100])
                        return True
                except Exception:
                    pass
                return False

            for _ in range(3):
                if is_ready():
                    print("Playwright 로그인 완료")
                    context.close()
                    return True
                if id_pw_visible():
                    fill_id_pw_if_possible()
                else:
                    fast_click_login()
                page.wait_for_timeout(300)

            if human_check_visible():
                print("보안 확인 화면이 감지되었습니다. 열린 크롬에서 인증을 완료하면 자동으로 이어집니다.")
            elif id_pw_visible() and not kakao_id:
                print("ID/PW 입력 화면입니다. 열린 크롬에서 로그인하면 자동으로 이어집니다.")
                print("자동 입력이 필요하면 KAKAO_ID, KAKAO_PW 환경변수를 설정하세요.")
            else:
                print("로그인 완료 대기 중...")

            while time.time() - start_time <= timeout:
                if is_ready():
                    print("Playwright 수동 로그인 완료 감지")
                    context.close()
                    return True
                if not human_check_visible():
                    if id_pw_visible():
                        fill_id_pw_if_possible()
                    else:
                        fast_click_login()
                page.wait_for_timeout(500)

            context.close()
            raise Exception("Playwright 로그인 대기 시간 초과")

    try:
        return run_once(cleanup_first=False)
    except Exception as e:
        msg = str(e)
        if "another process" in msg.lower() or "singleton" in msg.lower() or "process singleton" in msg.lower():
            print("Chrome 프로필이 사용 중입니다. 정리 후 Playwright 로그인을 재시도합니다.")
            return run_once(cleanup_first=True)
        raise


def wait_login(driver):
    """
    로그인 확인 고속 버전.
    - 이미 글쓰기/관리 화면이면 즉시 통과
    - 카카오 로그인 버튼/계정 선택은 빠르게 1~2회만 시도
    - ID/PW/보안확인 화면이면 수동 완료 대기
    """
    print("자동 로그인 확인 중...")

    def is_write_or_manage_ready():
        try:
            current = driver.current_url.lower()

            if "accounts.kakao" in current or "login" in current:
                return False

            found_title = driver.execute_script("""
                return !!document.querySelector('#post-title-inp, textarea[placeholder*="제목"]');
            """)

            if found_title:
                return True

            # 글쓰기 페이지가 아닌 관리 화면이면 로그인만 된 것으로 보고 통과
            if "/manage" in current:
                return True

            return False
        except Exception:
            return False

    def body_text():
        try:
            return driver.execute_script("return document.body.innerText || '';")
        except Exception:
            return ""

    def human_check_visible():
        try:
            text = body_text().lower()
            keys = ["사람인지", "보안 확인", "보안인증", "captcha", "recaptcha", "로봇", "보안문자"]
            if any(k.lower() in text for k in keys):
                return True

            for fr in driver.find_elements(By.TAG_NAME, "iframe"):
                src = (fr.get_attribute("src") or "").lower()
                title = (fr.get_attribute("title") or "").lower()
                if "captcha" in src or "recaptcha" in src or "captcha" in title:
                    return True
        except Exception:
            pass
        return False

    def id_pw_visible():
        try:
            return bool(driver.find_elements(By.XPATH, '//input[@type="password"]'))
        except Exception:
            return False

    def fast_click_login():
        if human_check_visible():
            return False
        try:
            current = driver.current_url.lower()
            text = body_text()
            lowered = text.lower()
            login_signals = [
                "accounts.kakao",
                "/auth/login",
                "카카오계정으로 로그인",
                "카카오 계정으로 로그인",
                "로그인 계정을 선택",
                "계정을 선택하세요",
            ]
            if not any(s.lower() in current or s.lower() in lowered for s in login_signals):
                return False
        except Exception:
            return False

        try:
            clicked = driver.execute_script("""
                const texts = [
                    '카카오톡 계정으로 로그인',
                    '카카오계정으로 로그인',
                    '카카오 계정으로 로그인',
                    '카카오톡으로 로그인',
                    '카카오로 로그인',
                    '로그인 계정을 선택하세요',
                    '계정을 선택하세요',
                    '계속',
                    '시작하기'
                ];

                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }

                function bad(t) {
                    return t.includes('다른 계정') || t.includes('계정 추가') || t.includes('취소');
                }

                const els = Array.from(document.querySelectorAll('button,a,div[role="button"],li,span,div'));

                let candidates = [];

                for (const el of els) {
                    const t = (el.innerText || el.textContent || '').trim();
                    const r = el.getBoundingClientRect();

                    if (!t) continue;
                    if (!visible(el)) continue;
                    if (r.width > 900 || r.height > 260) continue;
                    if (bad(t)) continue;

                    const hasEmail = t.includes('@');
                    const known = t.includes('imbliss') || t.includes('송') || t.includes('song') || t.includes('지호') || t.includes('강욱');
                    const match = texts.some(x => t.includes(x));

                    if (hasEmail || known || match) {
                        candidates.push({
                            el,
                            text:t,
                            score:(hasEmail ? 0 : 10) + (known ? 0 : 5) + (match ? 0 : 20),
                            area:r.width*r.height,
                            y:r.y
                        });
                    }
                }

                candidates.sort((a,b) => a.score - b.score || a.y - b.y || a.area - b.area);

                for (const item of candidates) {
                    try {
                        item.el.scrollIntoView({block:'center'});
                        item.el.click();
                        return item.text;
                    } catch(e) {}
                }

                return '';
            """)

            if clicked:
                print("로그인 자동 클릭:", str(clicked).replace("\n", " ")[:100])
                time.sleep(0.05)
                return True
        except Exception:
            pass

        return False

    # 이미 로그인되어 있으면 1초 이내 통과
    for _ in range(2):
        if is_write_or_manage_ready():
            print("자동 로그인 완료")
            return True
        time.sleep(0.05)

    # 로그인 버튼/계정 선택 빠르게 2회만 시도
    for _ in range(2):
        if human_check_visible():
            break

        if fast_click_login():
            for _ in range(6):
                if is_write_or_manage_ready():
                    print("로그인 완료")
                    return True
                if human_check_visible() or id_pw_visible():
                    break
                time.sleep(0.05)

        if is_write_or_manage_ready():
            print("로그인 완료")
            return True

    if human_check_visible():
        print("사람인지 확인/보안 확인 화면 감지됨")
        print("열린 크롬에서 인증 완료하면 자동으로 이어서 진행합니다.")
    elif id_pw_visible():
        print("ID/PW 입력창 감지됨")
        print("열린 크롬에서 로그인 완료하면 자동으로 이어서 진행합니다.")
    else:
        print("로그인 완료 대기 중...")

    start_time = time.time()
    while True:
        if is_write_or_manage_ready():
            print("수동 로그인 완료 감지")
            return True

        # 사람인지 확인 중에는 클릭하지 않음
        if not human_check_visible() and not id_pw_visible():
            fast_click_login()

        if time.time() - start_time > 600:
            raise Exception("로그인 대기 시간 초과")

        time.sleep(0.1)


def cancel_saved_draft_popup(driver):
    """
    티스토리 임시저장 글 이어쓰기 팝업 빠른 취소.
    WebDriverWait를 쓰지 않고 즉시 탐색하므로 없을 때도 거의 지연 없음.
    """
    # 브라우저 alert
    try:
        alert = driver.switch_to.alert
        text = alert.text
        print("임시저장 팝업 감지 - 취소:", text.replace("\n", " ")[:80])
        alert.dismiss()
        time.sleep(0.05)
        return True
    except Exception:
        pass

    # HTML 모달/버튼 즉시 클릭
    try:
        clicked = driver.execute_script("""
            const els = Array.from(document.querySelectorAll('button,a,div[role="button"],span'));

            function visible(el) {
                const r = el.getBoundingClientRect();
                return r.width > 0 && r.height > 0;
            }

            for (const el of els) {
                const t = (el.innerText || el.textContent || '').trim();
                const r = el.getBoundingClientRect();

                if (!t) continue;
                if (!visible(el)) continue;
                if (r.width > 300 || r.height > 120) continue;

                if (t === '취소' || t.includes('취소')) {
                    el.click();
                    return t;
                }
            }

            return '';
        """)

        if clicked:
            print("임시저장 모달 감지 - 취소")
            time.sleep(0.05)
            return True

    except Exception:
        pass

    return False


def cancel_all_saved_draft_popups(driver, max_count=2):
    """
    임시저장 팝업이 연속으로 뜨는 경우만 빠르게 처리.
    """
    for _ in range(max_count):
        dismissed = False

        try:
            if safe_dismiss_alert(driver):
                dismissed = True
        except Exception:
            pass

        try:
            if cancel_saved_draft_popup(driver):
                dismissed = True
        except Exception:
            pass

        if not dismissed:
            break

        time.sleep(0.05)


# =========================================================
# 제목 입력
# =========================================================

def wait_write_page_loaded(driver, timeout=8):
    """
    제목 입력창 대기 고속 버전.
    #post-title-inp 또는 제목 placeholder textarea만 확인한다.
    """
    end_time = time.time() + timeout

    while time.time() < end_time:
        try:
            driver.switch_to.default_content()

            found = driver.execute_script("""
                return !!document.querySelector('#post-title-inp, textarea[placeholder*="제목"]');
            """)

            if found:
                return True

        except Exception:
            pass

        time.sleep(0.08)

    return False


def input_title(driver, title):
    """
    제목 입력 고속 버전.
    active element/XPath 대기 없이 제목 textarea를 JS로 바로 입력한다.
    """
    driver.switch_to.default_content()

    # 임시저장 alert/모달이 있으면 빠르게 한 번만 처리
    try:
        safe_dismiss_alert(driver)
    except Exception:
        pass

    try:
        cancel_saved_draft_popup(driver)
    except Exception:
        pass

    print("제목 입력창 대기 중...")

    if not wait_write_page_loaded(driver, timeout=8):
        debug_path = get_debug_path("debug_title_page.html") if "get_debug_path" in globals() else os.path.join(os.getcwd(), "debug_title_page.html")

        try:
            with open(debug_path, "w", encoding="utf-8") as f:
                f.write(driver.page_source)
        except Exception:
            pass

        raise Exception(f"제목 입력창 준비 실패 / 디버그 저장: {debug_path}")

    # 제목 textarea 직접 입력
    ok = False
    info = None

    try:
        info = driver.execute_script("""
            const el = document.querySelector('#post-title-inp, textarea[placeholder*="제목"]');

            if (!el) {
                return {ok:false, reason:'no-title-element'};
            }

            el.scrollIntoView({block:'center'});
            el.focus();

            const value = arguments[0];

            const proto = el.tagName === 'TEXTAREA'
                ? window.HTMLTextAreaElement.prototype
                : window.HTMLInputElement.prototype;

            const setter = Object.getOwnPropertyDescriptor(proto, 'value').set;
            setter.call(el, value);

            el.dispatchEvent(new Event('input', {bubbles:true}));
            el.dispatchEvent(new Event('change', {bubbles:true}));
            el.dispatchEvent(new KeyboardEvent('keydown', {bubbles:true}));
            el.dispatchEvent(new KeyboardEvent('keyup', {bubbles:true}));
            el.dispatchEvent(new Event('blur', {bubbles:true}));

            return {
                ok:true,
                tag: el.tagName,
                id: el.id || '',
                placeholder: el.getAttribute('placeholder') || '',
                className: (el.className || '').toString(),
                length: el.value.length
            };
        """, title)

        ok = bool(info and info.get("ok"))

    except Exception:
        ok = False

    if not ok:
        # JS 입력 실패 시 키보드 fallback
        try:
            elem = driver.find_element(By.CSS_SELECTOR, '#post-title-inp, textarea[placeholder*="제목"]')
            elem.click()
            elem.send_keys(Keys.CONTROL, "a")
            elem.send_keys(Keys.DELETE)
            elem.send_keys(title)
            ok = True
            info = {"ok": True, "fallback": "keyboard"}
        except Exception as e:
            raise Exception(f"제목 입력 실패: {e}")

    print("현재 커서 위치:", info)
    print("제목 입력 완료")


# =========================================================
# HTML 모드 / 본문 입력
# =========================================================

def switch_to_html_mode(driver):
    driver.switch_to.default_content()

    if is_html_mode_active(driver):
        print("HTML 모드 이미 활성")
        return True

    for attempt in range(1, 4):
        driver.switch_to.default_content()
        print(f"HTML 모드 전환 시도 {attempt}/3")

        opened = safe_click(driver, [
            '//*[@id="editor-mode-layer-btn-open"]',
            '//*[@id="editor-mode-layer-btn"]'
        ], timeout=1.5)

        if not opened:
            opened = bool(driver.execute_script(r"""
                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }
                const nodes = Array.from(document.querySelectorAll('button,a,span,div[role="button"]'));
                const candidates = [];
                for (const el of nodes) {
                    const t = (el.innerText || el.textContent || '').trim();
                    const id = (el.id || '').toLowerCase();
                    const cls = (el.className || '').toString().toLowerCase();
                    const aria = (el.getAttribute('aria-haspopup') || '').toLowerCase();
                    const r = el.getBoundingClientRect();
                    if (!visible(el)) continue;
                    if (r.width > 240 || r.height > 90) continue;
                    if (t !== '기본모드' && t !== '마크다운') continue;
                    if (id.includes('editor-mode') || cls.includes('mode') || aria) {
                        candidates.push({el, area:r.width * r.height, y:r.y});
                    }
                }
                candidates.sort((a,b) => a.area - b.area || a.y - b.y);
                for (const item of candidates) {
                    try { item.el.click(); return true; } catch(e) {}
                }
                return false;
            """))

        time.sleep(0.5)

        clicked_html = safe_click(driver, [
            '//*[@id="editor-mode-html-tistory"]',
            '//*[@id="editor-mode-html"]',
            '//*[self::button or self::li or self::a or @role="menuitem"][normalize-space()="HTML"]'
        ], timeout=2.0)

        if not clicked_html:
            clicked_html = bool(driver.execute_script(r"""
                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }
                const nodes = Array.from(document.querySelectorAll('button,a,li,span,div[role="button"],div[role="menuitem"]'));
                const candidates = [];
                for (const el of nodes) {
                    const t = (el.innerText || el.textContent || '').trim();
                    const r = el.getBoundingClientRect();
                    if (!visible(el)) continue;
                    if (t !== 'HTML') continue;
                    if (r.width > 260 || r.height > 120) continue;
                    candidates.push({el, area:r.width * r.height, y:r.y});
                }
                candidates.sort((a,b) => a.area - b.area || a.y - b.y);
                for (const item of candidates) {
                    try { item.el.click(); return true; } catch(e) {}
                }
                return false;
            """))

        if not clicked_html:
            print("HTML 메뉴 항목 클릭 실패")
            time.sleep(0.4)
            continue

        accept_tistory_mode_alerts(driver, max_wait=3.0)

        end = time.time() + 8
        while time.time() < end:
            driver.switch_to.default_content()
            if is_html_mode_active(driver):
                print("HTML 모드 전환 완료")
                return True
            time.sleep(0.3)

    driver.switch_to.default_content()
    print("HTML 모드 전환 실패")
    return False


def is_html_mode_active(driver):
    driver.switch_to.default_content()
    try:
        if bool(driver.execute_script(r"""
            function visible(el) {
                const r = el.getBoundingClientRect();
                return r.width > 0 && r.height > 0;
            }
            const modeButton = document.querySelector('#editor-mode-layer-btn-open .mce-txt, #editor-mode-layer-btn .mce-txt');
            if (modeButton && (modeButton.innerText || modeButton.textContent || '').trim() === 'HTML') return true;
            if (Array.from(document.querySelectorAll('.CodeMirror')).some(el => visible(el))) return true;
            if (Array.from(document.querySelectorAll('.cm-editor,.cm-content')).some(el => visible(el))) return true;
            const textareas = Array.from(document.querySelectorAll('textarea'));
            return textareas.some(ta => {
                const id = (ta.id || '').toLowerCase();
                const ph = (ta.getAttribute('placeholder') || '').toLowerCase();
                if (id.includes('post-title') || id.includes('title')) return false;
                if (ph.includes('제목') || ph.includes('title')) return false;
                return visible(ta);
            });
        """)):
            return True
    except Exception:
        pass

    try:
        return bool(driver.execute_script(r"""
            function visible(el) {
                if (!el) return false;
                const r = el.getBoundingClientRect();
                return r.width > 0 && r.height > 0;
            }
            const modeButton = document.querySelector('#editor-mode-layer-btn-open .mce-txt, #editor-mode-layer-btn .mce-txt');
            if (modeButton && (modeButton.innerText || modeButton.textContent || '').trim() === 'HTML') return true;
            if (Array.from(document.querySelectorAll('.CodeMirror.cm-s-tistory-html')).some(el => visible(el))) return true;
            if (visible(document.querySelector('#editor-tistory'))) return true;
            return false;
        """))
    except Exception:
        return False


def get_editor_text_len(driver):
    script = r"""
    function isBad(el) {
        const id = (el.id || '').toLowerCase();
        const name = (el.name || '').toLowerCase();
        const ph = (el.placeholder || '').toLowerCase();
        const cls = (el.className || '').toString().toLowerCase();

        if (id.includes('post-title')) return true;
        if (id.includes('title')) return true;
        if (id.includes('tag')) return true;
        if (id.includes('urlpublish')) return true;
        if (id.includes('url')) return true;
        if (name.includes('tag')) return true;
        if (name.includes('url')) return true;
        if (ph.includes('태그')) return true;
        if (ph.includes('제목')) return true;
        if (cls.includes('tag')) return true;
        if (cls.includes('title')) return true;

        return false;
    }

    const cm = document.querySelector('.cm-content[contenteditable="true"], .cm-content');
    if (cm && cm.innerText && cm.innerText.trim().length > 0) return cm.innerText.length;

    const editables = Array.from(document.querySelectorAll('[contenteditable="true"]'));
    for (const el of editables) {
        if (!isBad(el) && el.innerText && el.innerText.trim().length > 0) {
            return el.innerText.length;
        }
    }

    const textareas = Array.from(document.querySelectorAll('textarea'));
    for (const ta of textareas) {
        if (!isBad(ta) && ta.value && ta.value.trim().length > 0) {
            return ta.value.length;
        }
    }

    return 0;
    """

    try:
        return int(driver.execute_script(script) or 0)
    except Exception:
        return 0


def paste_html_by_keyboard(driver, html_text):
    pyperclip.copy(html_text)

    candidates = [
        '//div[contains(@class,"cm-content")]',
        '//div[contains(@class,"CodeMirror")]',
        '//div[@contenteditable="true" and not(contains(@id,"title")) and not(contains(@id,"tag"))]',
        '//textarea[not(contains(@id,"post-title")) and not(contains(@id,"title")) and not(contains(@id,"tag")) and not(contains(@id,"urlPublish")) and not(contains(@placeholder,"태그")) and not(contains(@placeholder,"제목"))]'
    ]

    for xp in candidates:
        try:
            elem = WebDriverWait(driver, 5).until(
                EC.presence_of_element_located((By.XPATH, xp))
            )
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", elem)
            time.sleep(0.3)

            elem.click()
            elem.send_keys(Keys.CONTROL, "a")
            time.sleep(0.05)
            elem.send_keys(Keys.DELETE)
            time.sleep(0.05)
            elem.send_keys(Keys.CONTROL, "v")
            time.sleep(2)

            if get_editor_text_len(driver) > 200:
                return True

        except Exception:
            pass

    return False


def input_body_js_then_verify(driver, html_text):
    script = r"""
    const value = arguments[0];

    function fire(el) {
        el.dispatchEvent(new Event('input', {bubbles:true}));
        el.dispatchEvent(new Event('change', {bubbles:true}));
        el.dispatchEvent(new KeyboardEvent('keydown', {bubbles:true}));
        el.dispatchEvent(new KeyboardEvent('keyup', {bubbles:true}));
    }

    function isVisible(el) {
        const r = el.getBoundingClientRect();
        return r.width > 0 && r.height > 0;
    }

    function isBad(el) {
        const id = (el.id || '').toLowerCase();
        const name = (el.name || '').toLowerCase();
        const ph = (el.placeholder || '').toLowerCase();
        const cls = (el.className || '').toString().toLowerCase();

        if (id.includes('post-title')) return true;
        if (id.includes('title')) return true;
        if (id.includes('tag')) return true;
        if (id.includes('urlpublish')) return true;
        if (id.includes('url')) return true;
        if (name.includes('tag')) return true;
        if (name.includes('url')) return true;
        if (ph.includes('태그')) return true;
        if (ph.includes('제목')) return true;
        if (cls.includes('tag')) return true;
        if (cls.includes('title')) return true;

        return false;
    }

    const cm = document.querySelector('.cm-content[contenteditable="true"], .cm-content');
    if (cm && isVisible(cm) && !isBad(cm)) {
        cm.focus();
        document.execCommand('selectAll', false, null);
        document.execCommand('delete', false, null);
        document.execCommand('insertText', false, value);
        fire(cm);
        return 'cm-content';
    }

    const editables = Array.from(document.querySelectorAll('[contenteditable="true"]'));
    for (const el of editables) {
        if (isVisible(el) && !isBad(el)) {
            el.focus();
            document.execCommand('selectAll', false, null);
            document.execCommand('delete', false, null);
            document.execCommand('insertHTML', false, value);
            fire(el);
            return 'contenteditable';
        }
    }

    const textareas = Array.from(document.querySelectorAll('textarea'));
    for (const ta of textareas) {
        if (isVisible(ta) && !isBad(ta)) {
            ta.focus();
            ta.value = value;
            fire(ta);
            return 'textarea';
        }
    }

    return '';
    """

    try:
        result = driver.execute_script(script, html_text)
        time.sleep(2)

        length = get_editor_text_len(driver)

        if result and length > 200:
            print("HTML 본문 JS 입력 완료:", result, "길이:", length)
            return True

        print("HTML 본문 JS 입력 실패 또는 너무 짧음:", result, "길이:", length)

    except Exception:
        pass

    return False


def dump_editor_candidates(driver):
    try:
        info = driver.execute_script(r"""
        const nodes = Array.from(document.querySelectorAll(
          'textarea,input,[contenteditable="true"],.CodeMirror,.CodeMirror-scroll,.CodeMirror-code,.CodeMirror-lines,.cm-editor,.cm-content,.ace_editor,.ace_text-input'
        ));

        return nodes.map((el, i) => {
          const r = el.getBoundingClientRect();
          return {
            i,
            tag: el.tagName,
            id: el.id || '',
            name: el.getAttribute('name') || '',
            cls: (el.className || '').toString(),
            placeholder: el.getAttribute('placeholder') || '',
            type: el.getAttribute('type') || '',
            textLen: (el.innerText || '').length,
            valueLen: (el.value || '').length,
            width: Math.round(r.width),
            height: Math.round(r.height),
            x: Math.round(r.x),
            y: Math.round(r.y),
            visible: !!(r.width && r.height)
          }
        });
        """)

        debug_txt = get_debug_path("debug_editor_candidates.txt")
        with open(debug_txt, "w", encoding="utf-8") as f:
            for item in info:
                f.write(str(item) + "\n")

        debug_html = get_debug_path("debug_tistory_body.html")
        with open(debug_html, "w", encoding="utf-8") as f:
            f.write(driver.page_source)

        print("에디터 후보 저장:", debug_txt)
        print("HTML 디버그 저장:", debug_html)

    except Exception as e:
        print("디버그 저장 실패:", e)


def get_editor_text_len(driver):
    script = r"""
    const cms = Array.from(document.querySelectorAll('.CodeMirror'));
    for (const el of cms) {
        if (el.CodeMirror) {
            const v = el.CodeMirror.getValue() || '';
            if (v.trim().length > 0) return v.length;
        }
    }

    const selectors = ['.cm-content', '[contenteditable="true"]', 'textarea'];

    function bad(el) {
        const id = (el.id || '').toLowerCase();
        const name = (el.name || '').toLowerCase();
        const ph = (el.placeholder || '').toLowerCase();

        if (id.includes('post-title') || id.includes('title')) return true;
        if (id.includes('tag') || name.includes('tag') || ph.includes('태그')) return true;
        if (id.includes('urlpublish') || id.includes('url') || name.includes('url')) return true;
        if (ph.includes('제목')) return true;
        return false;
    }

    for (const sel of selectors) {
      const els = Array.from(document.querySelectorAll(sel));
      for (const el of els) {
        if (bad(el)) continue;
        const value = el.value || el.innerText || el.textContent || '';
        if (value.trim().length > 0) return value.length;
      }
    }

    return 0;
    """

    try:
        return int(driver.execute_script(script) or 0)
    except Exception:
        return 0


def input_body_codemirror_sync(driver, html_text):
    """
    티스토리 HTML 모드의 CodeMirror에 입력하고,
    cm.save(), 원본 textarea input/change, blur/focus 이벤트까지 발생시켜
    티스토리 내부 저장 state에 반영되도록 한다.
    """
    driver.switch_to.default_content()

    script = r"""
    const value = arguments[0];

    function fire(el) {
        if (!el) return;
        el.dispatchEvent(new Event('input', {bubbles:true}));
        el.dispatchEvent(new Event('change', {bubbles:true}));
        el.dispatchEvent(new KeyboardEvent('keydown', {bubbles:true, key:' '}));
        el.dispatchEvent(new KeyboardEvent('keyup', {bubbles:true, key:' '}));
        el.dispatchEvent(new FocusEvent('blur', {bubbles:true}));
    }

    const cms = Array.from(document.querySelectorAll('.CodeMirror'));

    for (const el of cms) {
        try {
            if (!el.CodeMirror) continue;

            const cm = el.CodeMirror;

            cm.focus();
            cm.setValue(value);
            cm.setCursor(cm.lineCount(), 0);
            cm.replaceRange('\\n', {line: cm.lineCount(), ch: 0});
            cm.replaceRange('', {line: cm.lineCount() - 1, ch: 0}, {line: cm.lineCount(), ch: 0});
            cm.save && cm.save();

            const ta = cm.getTextArea ? cm.getTextArea() : null;
            if (ta) {
                ta.value = cm.getValue();
                fire(ta);
            }

            fire(el);

            return {
                ok: true,
                type: 'CodeMirror',
                len: cm.getValue().length,
                textareaLen: ta ? ta.value.length : -1
            };
        } catch(e) {}
    }

    return {ok:false, type:'none', len:0, textareaLen:0};
    """

    try:
        result = driver.execute_script(script, html_text)
        time.sleep(0.3)

        input_len = int((result or {}).get("len", 0) or 0)
        textarea_len = int((result or {}).get("textareaLen", -1) or -1)
        expected_len = len(str(html_text or ""))

        if (
            result
            and result.get("ok")
            and input_len == expected_len
            and textarea_len == expected_len
        ):
            print("CodeMirror 동기화 입력 완료:", result)

            # Tistory updates its internal editor state asynchronously after
            # CodeMirror/textarea events. Give that state time to settle before
            # changing modes; switching immediately can drop the final block.
            stable = False
            for _ in range(10):
                state = driver.execute_script("""
                    const expected = arguments[0];
                    for (const el of Array.from(document.querySelectorAll('.CodeMirror'))) {
                        if (!el.CodeMirror) continue;
                        const cm = el.CodeMirror;
                        const ta = cm.getTextArea ? cm.getTextArea() : null;
                        const cmLen = (cm.getValue() || '').length;
                        const taLen = ta ? (ta.value || '').length : -1;
                        if (cmLen === expected && taLen === expected) {
                            return {ok:true, cmLen, taLen};
                        }
                    }
                    return {ok:false};
                """, expected_len) or {}
                if state.get("ok"):
                    stable = True
                    break
                time.sleep(0.15)

            if not stable:
                print("CodeMirror 내부 상태 길이 불일치 - 기본모드 전환 보류")
                return False

            time.sleep(0.5)

            # HTML 모드에서 기본모드로 전환해 티스토리 내부 state 확정
            if switch_to_basic_mode_after_html(driver):
                return True
            print("CodeMirror 입력은 됐지만 기본모드 전환 실패")
            return False

        print(
            "CodeMirror 동기화 입력 실패:",
            result,
            f"/ expectedLen={expected_len}"
        )

    except Exception as e:
        print("CodeMirror 동기화 입력 예외:", str(e)[:120])

    return False


def input_body_keyboard_fallback(driver, html_text):
    """
    CodeMirror sync 실패 시, CodeMirror wrapper 클릭 후 실제 Ctrl+V.
    """
    driver.switch_to.default_content()
    pyperclip.copy(html_text)

    try:
        elem = driver.find_element(By.CSS_SELECTOR, ".CodeMirror")
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", elem)
        time.sleep(0.05)
        elem.click()
        time.sleep(0.05)

        ActionChains(driver)\
            .key_down(Keys.CONTROL)\
            .send_keys("a")\
            .key_up(Keys.CONTROL)\
            .send_keys(Keys.DELETE)\
            .key_down(Keys.CONTROL)\
            .send_keys("v")\
            .key_up(Keys.CONTROL)\
            .perform()

        time.sleep(0.1)

        length = get_editor_text_len(driver)

        if length > 200:
            print("CodeMirror 키보드 붙여넣기 완료 길이:", length)
            if switch_to_basic_mode_after_html(driver):
                return True
            print("키보드 붙여넣기는 됐지만 기본모드 전환 실패")
            return False

    except Exception as e:
        print("CodeMirror 키보드 fallback 실패:", str(e)[:120])

    return False


def switch_to_basic_mode_after_html(driver):
    """
    HTML 입력 후 실제 기본모드로 전환한다.
    클릭 성공만으로 완료 처리하지 않고, alert 승인 후 CodeMirror가 사라지고
    contenteditable 본문이 보이는지까지 확인한다.
    """
    driver.switch_to.default_content()

    try:
        opened = safe_click(driver, [
            '//*[@id="editor-mode-layer-btn-open"]',
            '//button[contains(.,"HTML")]',
            '//*[self::button or self::a or @role="button"][contains(.,"HTML")]'
        ], timeout=1.2)

        if not opened:
            opened = bool(driver.execute_script("""
                const nodes = Array.from(document.querySelectorAll('button,a,span,div[role="button"]'));
                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }
                let candidates = [];
                for (const el of nodes) {
                    const t = (el.innerText || el.textContent || '').trim();
                    const r = el.getBoundingClientRect();
                    if (!visible(el)) continue;
                    if (r.width > 260 || r.height > 120) continue;
                    if (t === 'HTML' || t.includes('HTML')) {
                        candidates.push({el, area:r.width*r.height, y:r.y});
                    }
                }
                candidates.sort((a,b) => a.area - b.area || a.y - b.y);
                for (const item of candidates) {
                    try { item.el.click(); return true; } catch(e) {}
                }
                return false;
            """))

        time.sleep(0.35)

        clicked = safe_click(driver, [
            '//*[@id="editor-mode-kakao"]',
            '//*[@id="editor-mode-default"]',
            '//button[normalize-space()="기본모드"]',
            '//li[normalize-space()="기본모드"]',
            '//span[normalize-space()="기본모드"]',
            '//*[normalize-space()="기본모드"]'
        ], timeout=1.5)

        if not clicked:
            clicked = bool(driver.execute_script("""
                const nodes = Array.from(document.querySelectorAll('button,a,li,span,div[role="button"]'));
                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }
                let candidates = [];
                for (const el of nodes) {
                    const t = (el.innerText || el.textContent || '').trim();
                    const r = el.getBoundingClientRect();
                    if (!visible(el)) continue;
                    if (r.width > 300 || r.height > 140) continue;
                    if (t === '기본모드') {
                        candidates.push({el, area:r.width*r.height, y:r.y});
                    }
                }
                candidates.sort((a,b) => a.area - b.area || a.y - b.y);
                for (const item of candidates) {
                    try { item.el.click(); return true; } catch(e) {}
                }
                return false;
            """))

        if clicked:
            accept_tistory_mode_alerts(driver, max_wait=3.0)
            if wait_basic_mode_ready(driver, timeout=8.0):
                print("HTML 입력 후 기본모드 전환 완료")
                return True

            print("기본모드 전환 재시도")
            if ensure_basic_mode(driver):
                print("HTML 입력 후 기본모드 전환 완료")
                return True

    except Exception as e:
        print("기본모드 전환 실패 예외:", str(e)[:120])

    print("기본모드 전환 실패 - HTML 모드에 남아 있음")
    return False


def _merge_inline_style(existing, added):
    pairs = []
    for chunk in [existing, added]:
        for item in str(chunk or "").split(";"):
            item = item.strip()
            if not item or ":" not in item:
                continue
            name = item.split(":", 1)[0].strip().lower()
            if not name:
                continue
            pairs = [p for p in pairs if p[0] != name]
            pairs.append((name, item))
    return "; ".join(item for _, item in pairs)


def inline_css_styles_for_tistory(html_text):
    """
    Tistory can strip <style> after save. Inline CSS so visual boxes/cards survive.
    """
    if not html_text or "<style" not in str(html_text).lower():
        return html_text

    text = str(html_text)
    try:
        soup = BeautifulSoup(text, "lxml")
        style_nodes = soup.find_all("style")
        css_text = "\n".join(node.get_text("\n") for node in style_nodes)
        css_text = re.sub(r"/\*[\s\S]*?\*/", "", css_text)
        applied = 0

        for selector_block, declarations in re.findall(r"([^{}]+)\{([^{}]+)\}", css_text):
            selector_block = selector_block.strip()
            declarations = re.sub(r"\s+", " ", declarations).strip().rstrip(";")
            if not selector_block or not declarations or selector_block.startswith("@"):
                continue

            for selector in selector_block.split(","):
                selector = selector.strip()
                if not selector or selector.startswith("@"):
                    continue
                selector = re.sub(r":{1,2}[a-zA-Z0-9_-]+(?:\([^)]*\))?", "", selector).strip()
                if not selector:
                    continue
                try:
                    nodes = soup.select(selector)
                except Exception:
                    continue
                for node in nodes:
                    if getattr(node, "name", None) in ("html", "head", "body", "style", "script", "meta", "title", "link"):
                        continue
                    node["style"] = _merge_inline_style(node.get("style", ""), declarations)
                    applied += 1

        for node in style_nodes:
            node.decompose()

        if applied > 0:
            print(f"본문 CSS 인라인 변환: {applied}개 요소")
            return str(soup)
    except Exception as e:
        print("본문 CSS 인라인 변환 실패:", str(e)[:120])

    return text


def extract_body_content(html_text):
    """
    Full HTML document에서 Tistory 본문에 넣을 내용을 추출한다.
    DOCTYPE/head/html/body 래퍼는 빼되, head 안 style은 본문 앞에 보존한다.
    style을 버리면 글자는 같아도 카드/박스/색상 같은 HTML 형식이 사라진다.
    """
    text = inline_css_styles_for_tistory(str(html_text or ""))
    style_blocks = re.findall(r'<style\b[^>]*>[\s\S]*?</style>', text, flags=re.IGNORECASE)

    m = re.search(r'<body[^>]*>(.*?)</body>', text, re.IGNORECASE | re.DOTALL)
    if m:
        body = m.group(1).strip()
    else:
        body = text.strip()

    styles = "\n".join(s.strip() for s in style_blocks if s and s.strip())
    if styles and styles not in body:
        return styles + "\n" + body
    return body


def _try_insert_to_contenteditable(driver, body_content):
    """
    현재 컨텍스트(메인 또는 iframe)의 contenteditable에 body_content 삽입 시도.
    성공하면 {ok, len, method} 반환, 실패하면 {ok: False, error} 반환.
    """
    return driver.execute_script("""
        const content = arguments[0];

        function syncTinyMce(el) {
            try {
                if (window.tinymce && window.tinymce.activeEditor) {
                    window.tinymce.activeEditor.setContent(el.innerHTML || content);
                    window.tinymce.activeEditor.save && window.tinymce.activeEditor.save();
                }
            } catch(e) {}

            try {
                if (window.parent && window.parent.tinymce && window.parent.tinymce.activeEditor) {
                    window.parent.tinymce.activeEditor.setContent(el.innerHTML || content);
                    window.parent.tinymce.activeEditor.save && window.parent.tinymce.activeEditor.save();
                }
            } catch(e) {}
        }

        function bad(el) {
            const id  = (el.id || '').toLowerCase();
            const ph  = (el.getAttribute('placeholder') || '').toLowerCase();
            const cls = (el.className || '').toString().toLowerCase();
            if (id.includes('post-title') || id.includes('title')) return true;
            if (id.includes('tag') || ph.includes('태그') || ph.includes('제목')) return true;
            if (cls.includes('tag')) return true;
            return false;
        }

        const editables = Array.from(
            document.querySelectorAll('[contenteditable], [contenteditable="true"], [contenteditable=""]')
        );
        if (
            document.body &&
            !editables.includes(document.body) &&
            (
                document.designMode === 'on' ||
                document.body.isContentEditable ||
                String(document.body.getAttribute('contenteditable') || '').toLowerCase() !== ''
            )
        ) {
            editables.push(document.body);
        }

        for (const el of editables) {
            if (bad(el)) continue;
            const r = el.getBoundingClientRect();
            if (r.width <= 0 || r.height <= 0) continue;

            try {
                el.focus();
                document.execCommand('selectAll', false, null);
                document.execCommand('insertHTML', false, content);
                el.dispatchEvent(new Event('input',  {bubbles: true}));
                el.dispatchEvent(new Event('change', {bubbles: true}));
                el.dispatchEvent(new KeyboardEvent('keyup', {bubbles: true, key: 'End'}));
                syncTinyMce(el);
                return {ok: true, len: el.innerHTML.length, method: 'execCommand'};
            } catch(e1) {
                try {
                    el.innerHTML = content;
                    el.dispatchEvent(new Event('input',  {bubbles: true}));
                    el.dispatchEvent(new Event('change', {bubbles: true}));
                    syncTinyMce(el);
                    return {ok: true, len: el.innerHTML.length, method: 'innerHTML'};
                } catch(e2) {
                    return {ok: false, error: e2.message};
                }
            }
        }

        return {ok: false, error: 'contenteditable not found'};
    """, body_content)


def input_body_via_contenteditable(driver, html_text):
    """
    기본모드 contenteditable에 HTML을 직접 삽입한다.

    목적:
      CDN 이미지(kakaocdn.net)가 포함된 HTML을 HTML 모드에 넣고
      기본모드로 전환하면 Tistory keditor가 CDN 이미지를 재처리하면서
      텍스트가 모두 사라지는 문제를 우회한다.

    방법:
      1) CodeMirror가 비어있는 상태에서 기본모드로 전환 (내용 없으므로 손실 없음)
      2) 이제 보이는 contenteditable에 body 내용만 추출해 직접 삽입
         - 메인 프레임 먼저 시도, 없으면 iframe 순회
    """
    driver.switch_to.default_content()

    # CodeMirror가 비어있는 상태에서 기본모드 전환 → contenteditable이 화면에 나타남
    # (이 시점 전환은 CodeMirror가 비어있으므로 텍스트 손실 없음)
    switch_to_basic_mode_after_html(driver)
    time.sleep(0.5)

    driver.switch_to.default_content()
    body_content = extract_body_content(html_text)

    # 1차: 메인 프레임에서 시도
    try:
        result = _try_insert_to_contenteditable(driver, body_content)
        if result and result.get('ok') and int(result.get('len', 0)) > 200:
            print("contenteditable 직접 입력 완료 (메인):", result)
            time.sleep(0.4)
            return True
        print("contenteditable 메인 프레임 실패:", result)
    except Exception as e:
        print("contenteditable 메인 프레임 예외:", str(e)[:80])

    # 2차: iframe 순회
    driver.switch_to.default_content()
    try:
        iframes = driver.find_elements(By.TAG_NAME, "iframe")
        for iframe in iframes:
            try:
                driver.switch_to.frame(iframe)
                result = _try_insert_to_contenteditable(driver, body_content)
                driver.switch_to.default_content()
                if result and result.get('ok') and int(result.get('len', 0)) > 200:
                    print("contenteditable 직접 입력 완료 (iframe):", result)
                    time.sleep(0.4)
                    return True
            except Exception:
                driver.switch_to.default_content()
    except Exception as e:
        print("contenteditable iframe 순회 예외:", str(e)[:80])

    driver.switch_to.default_content()
    print("contenteditable 직접 입력 실패: 메인/iframe 모두 없음")
    return False


def clear_and_insert_body_via_contenteditable(driver, html_text):
    """
    에디터 초기화 + 즉시 contenteditable 삽입을 기본모드 상태에서 수행.

    핵심 아이디어:
      이미지 업로드 직후 에디터는 기본모드이므로 contenteditable에 접근 가능.
      이 시점에 바로 초기화 + 삽입하면 HTML 모드 전환이 불필요.
      HTML 모드 → 기본모드 전환 시 Tistory keditor가 CDN 이미지를 재처리하며
      텍스트를 날리는 문제를 완전히 우회한다.
    """
    # 1) 에디터 초기화 (기본모드 유지)
    clear_editor_body_before_final_html(driver)
    time.sleep(0.3)
    switch_to_basic_mode_after_html(driver)
    time.sleep(0.5)
    driver.switch_to.default_content()

    body_content = extract_body_content(html_text)

    # 2) 메인 프레임 시도
    try:
        result = _try_insert_to_contenteditable(driver, body_content)
        if result and result.get('ok') and int(result.get('len', 0)) > 200:
            print("에디터 초기화 후 즉시 삽입 완료 (메인):", result)
            return True
        print("에디터 초기화 후 즉시 삽입 메인 실패:", result)
    except Exception as e:
        print("에디터 초기화 후 즉시 삽입 메인 예외:", str(e)[:80])

    # 3) iframe 순회
    driver.switch_to.default_content()
    try:
        iframes = driver.find_elements(By.TAG_NAME, "iframe")
        print("에디터 초기화 후 즉시 삽입 iframe 개수:", len(iframes))
        for iframe in iframes:
            try:
                driver.switch_to.frame(iframe)
                result = _try_insert_to_contenteditable(driver, body_content)
                driver.switch_to.default_content()
                if result and result.get('ok') and int(result.get('len', 0)) > 200:
                    print("에디터 초기화 후 즉시 삽입 완료 (iframe):", result)
                    return True
                print("에디터 초기화 후 즉시 삽입 iframe 실패:", result)
            except Exception as e:
                print("에디터 초기화 후 즉시 삽입 iframe 개별 예외:", str(e)[:120])
                driver.switch_to.default_content()
    except Exception as e:
        print("에디터 초기화 후 즉시 삽입 iframe 예외:", str(e)[:80])

    driver.switch_to.default_content()
    print("에디터 초기화 후 즉시 삽입 실패 - 일반 방식으로 폴백")
    return False


def restore_cdn_src_after_basic_mode(driver):
    """
    기본모드 전환 후 DOM에 남아있는 img[data-cdn-url] 요소의 src를 복원한다.
    메인 프레임과 iframe 모두 시도.
    """
    js = """
        let count = 0;
        document.querySelectorAll('img[data-cdn-url]').forEach(function(img) {
            const url = img.getAttribute('data-cdn-url');
            if (url) {
                img.setAttribute('src', url);
                img.removeAttribute('data-cdn-url');
                count++;
            }
        });
        return count;
    """

    driver.switch_to.default_content()
    time.sleep(0.3)

    try:
        count = driver.execute_script(js)
        if count and int(count) > 0:
            print(f"CDN src 복원 완료 (메인): {count}개")
            return True
    except Exception:
        pass

    try:
        for iframe in driver.find_elements(By.TAG_NAME, "iframe"):
            try:
                driver.switch_to.frame(iframe)
                count = driver.execute_script(js)
                driver.switch_to.default_content()
                if count and int(count) > 0:
                    print(f"CDN src 복원 완료 (iframe): {count}개")
                    return True
            except Exception:
                driver.switch_to.default_content()
    except Exception as e:
        print("CDN src 복원 iframe 예외:", str(e)[:80])

    driver.switch_to.default_content()
    print("CDN src 복원 실패 (img[data-cdn-url] 없음 - 계속 진행)")
    return False


def input_body(driver, html_text):
    # CDN 이미지(kakaocdn.net) 포함 시:
    # src를 비우고 data-cdn-url에 보관 → CodeMirror 입력 → 기본모드 전환 (텍스트 보존)
    # → 기본모드에서 img[data-cdn-url].src 복원
    has_cdn_image = bool(re.search(r'https?://[^\s"\']*kakaocdn\.net', html_text))
    if has_cdn_image:
        html_to_input = re.sub(
            r'(<img\b[^>]*?)\bsrc="(https?://[^"]*kakaocdn\.net[^"]*)"',
            r'\1 src="about:blank" data-cdn-url="\2"',
            html_text,
            flags=re.IGNORECASE,
        )
        print(f"CDN 이미지 src 임시 제거: {html_text.count('kakaocdn.net')}개")
    else:
        html_to_input = html_text

    html_to_input = extract_body_content(html_to_input)

    if not switch_to_html_mode(driver):
        dump_editor_candidates(driver)
        raise Exception("HTML 모드 전환 실패 - 기본모드에서 이미지 업로드를 시작하지 않도록 중단")
    driver.switch_to.default_content()

    # HTML mode switch already waits for activation. Wait only until the
    # CodeMirror instance is actually ready instead of always sleeping 2 sec.
    editor_ready = False
    ready_deadline = time.time() + 1.5
    while time.time() < ready_deadline:
        try:
            editor_ready = bool(driver.execute_script("""
                return Array.from(document.querySelectorAll('.CodeMirror'))
                    .some(el => !!el.CodeMirror);
            """))
            if editor_ready:
                break
        except Exception:
            pass
        time.sleep(0.05)
    if not editor_ready:
        raise Exception("HTML 모드 CodeMirror 준비 시간 초과")

    print("원본 HTML 길이:", len(html_text), "/ HTML모드 입력 body 길이:", len(html_to_input))

    # 1) CodeMirror setValue + save + textarea 동기화
    if input_body_codemirror_sync(driver, html_to_input):
        if has_cdn_image:
            restore_cdn_src_after_basic_mode(driver)
        return

    # 2) 실제 키보드 붙여넣기 fallback
    if input_body_keyboard_fallback(driver, html_to_input):
        if has_cdn_image:
            restore_cdn_src_after_basic_mode(driver)
        return

    # 3) iframe 내부에서도 동일 시도
    iframes = driver.find_elements(By.TAG_NAME, "iframe")

    for iframe in iframes:
        try:
            driver.switch_to.default_content()
            driver.switch_to.frame(iframe)

            if input_body_codemirror_sync(driver, html_to_input):
                driver.switch_to.default_content()
                if has_cdn_image:
                    restore_cdn_src_after_basic_mode(driver)
                return

            if input_body_keyboard_fallback(driver, html_to_input):
                driver.switch_to.default_content()
                if has_cdn_image:
                    restore_cdn_src_after_basic_mode(driver)
                return

        except Exception:
            driver.switch_to.default_content()

    driver.switch_to.default_content()
    dump_editor_candidates(driver)

    raise Exception("HTML 본문 입력 실패 / debug_editor_candidates.txt 확인 필요")



# =========================================================
# 태그 입력
# =========================================================



def is_noise_tag_value(tag):
    raw = str(tag or "").strip()
    if not raw:
        return True

    lower = raw.lower()
    compact = re.sub(r"\s+", "", lower)

    if "__control__" in compact or compact in ("control", "ctrl", "ctrlv"):
        return True
    if re.search(r"https?://[^\s)]*/tag/", lower):
        return True
    if re.fullmatch(r"\[.*?\]\(https?://.*?\)", raw):
        return True
    if re.search(r"\]\(https?://", raw):
        return True

    return False


def split_and_clean_tag_list(text, limit=12):
    """
    HTML 맨 아래 쉼표 구분 태그 정리.
    사용자가 넣는 태그는 이미 # 없이 들어온다고 가정.
    - 쉼표 기준 분리
    - 최대 12개
    - 중복 제거
    """
    if not text:
        return ""

    text = str(text)
    text = text.replace("&nbsp;", " ")

    # HTML 태그 제거
    text = re.sub(r"<br\s*/?>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"</p\s*>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"</div\s*>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"<[^>]+>", " ", text)

    parts = re.split(r"[,，\n\r]+", text)

    cleaned = []
    seen = set()

    for part in parts:
        tag = str(part).strip()

        if not tag:
            continue
        if is_noise_tag_value(tag):
            continue

        # 라벨 제거
        tag = re.sub(r"^복사용\s*태그.*?:", "", tag).strip()
        tag = re.sub(r"^태그\s*[:：]", "", tag).strip()
        tag = re.sub(r"^tags?\s*[:：]", "", tag, flags=re.IGNORECASE).strip()

        # 혹시 들어온 경우만 제거. 기본은 # 없는 태그.
        tag = tag.replace("#", "").strip()

        tag = tag.strip(" -–—ㆍ·•[](){}<>")

        if not tag:
            continue
        if is_noise_tag_value(tag):
            continue

        if len(tag) > 30:
            continue

        bad_words = [
            "복사하기", "본문", "마무리", "정리", "끝", "copy", "html", "body"
        ]

        if any(b.lower() in tag.lower() for b in bad_words):
            continue

        key = tag.lower()

        if key in seen:
            continue

        seen.add(key)
        cleaned.append(tag)

        if len(cleaned) >= limit:
            break

    return ", ".join(cleaned)


def extract_bottom_12_tags_from_html_text(html_text):
    """
    HTML 제일 아래의 '태그:' 이후 내용을 태그칸 입력용으로 추출.
    태그는 쉼표 기준으로 최대 12개 사용.
    """
    if not html_text:
        return ""

    text = str(html_text)

    # </body> 또는 </html> 앞쪽만 확인
    closing_match = re.search(r"(</body>|</html>)", text, flags=re.IGNORECASE)

    if closing_match:
        body_part = text[:closing_match.start()]
    else:
        body_part = text

    tail = body_part[-15000:]

    # '태그:' 이후를 우선 추출
    m = re.search(r"태그\s*[:：]\s*([\s\S]*)$", tail, flags=re.IGNORECASE)

    if m:
        tags = split_and_clean_tag_list(m.group(1), limit=12)

        if tags:
            return tags

    # fallback: 기존처럼 마지막 쉼표 태그 줄 추출
    plain = re.sub(r"<br\s*/?>", "\n", tail, flags=re.IGNORECASE)
    plain = re.sub(r"</p\s*>", "\n", plain, flags=re.IGNORECASE)
    plain = re.sub(r"</div\s*>", "\n", plain, flags=re.IGNORECASE)
    plain = re.sub(r"<[^>]+>", "\n", plain)
    plain = plain.replace("&nbsp;", " ")

    lines = [
        re.sub(r"\s+", " ", line).strip()
        for line in plain.splitlines()
        if re.sub(r"\s+", " ", line).strip()
    ]

    for line in reversed(lines):
        if line.count(",") >= 5 or line.count("，") >= 5:
            tags = split_and_clean_tag_list(line, limit=12)

            if tags:
                return tags

    return ""


def clean_tags_text(tags_text):
    """
    티스토리 태그 입력용 정리.
    - # 제거
    - 쉼표/줄바꿈 기준 분리
    - 중복 제거
    - 빈 태그 제거
    """
    if not tags_text:
        return ""

    text = str(tags_text)

    # HTML 엔티티/불필요 문자 정리
    text = text.replace("&nbsp;", " ")
    text = text.replace("＃", "#")

    # 줄바꿈도 쉼표처럼 처리
    parts = re.split(r"[,，\n\r]+", text)

    cleaned = []
    seen = set()

    for part in parts:
        tag = str(part).strip()

        if not tag:
            continue

        # 앞뒤 # 제거, 중간의 단어 앞 #도 제거
        tag = tag.replace("#", "")
        tag = tag.strip()

        # 복사용 태그 같은 라벨 제거 방지
        tag = re.sub(r"^복사용\s*태그.*?:", "", tag).strip()

        # 디자인/라벨 텍스트가 태그로 섞이는 경우 제거
        noise = tag.replace(" ", "").lower()
        if noise in ("tags", "tag", "태그", "tagsection", "한색깔배지"):
            continue
        if "색깔" in tag and "배지" in tag:
            continue

        if not tag:
            continue

        key = tag.lower()

        if key in seen:
            continue

        seen.add(key)
        cleaned.append(tag)

    return ", ".join(cleaned)


def tag_list_from_text(tags_text, limit=12):
    cleaned = clean_tags_text(split_and_clean_tag_list(tags_text, limit=limit))
    return [t.strip() for t in cleaned.split(",") if t.strip() and not is_noise_tag_value(t)]


def collect_current_tistory_tags(driver):
    """Collect visible/current tag texts from Tistory editor UI."""
    driver.switch_to.default_content()
    try:
        tags = driver.execute_script(r"""
            const out = [];
            function visible(el) {
                const r = el.getBoundingClientRect();
                const st = window.getComputedStyle(el);
                return r.width > 0 && r.height > 0 && st.display !== 'none' && st.visibility !== 'hidden';
            }
            function add(text) {
                text = String(text || '').replace(/[#,]/g, ' ').replace(/\s+/g, ' ').trim();
                if (!text) return;
                if (text.length > 50) return;
                const compact = text.replace(/\s+/g, '').toLowerCase();
                if (compact.includes('__control__') || compact === 'control' || compact === 'ctrl' || compact === 'ctrlv') return;
                if (/https?:\/\/[^\s)]*\/tag\//i.test(text)) return;
                if (/^(태그|입력|삭제|추가|enter)$/i.test(text)) return;
                if (!out.includes(text)) out.push(text);
            }

            const input = document.querySelector('#tagText, input[name="tagText"], input[placeholder*="태그"]');
            if (input && input.value) {
                String(input.value).split(/[,，\n\r]+/).forEach(add);
            }

            const root = input ? (input.closest('.area_tag, .wrap_tag, .box_tag, .tag, [class*="tag"]') || input.parentElement || document) : document;
            const nodes = Array.from(root.querySelectorAll('span, a, button, li, em, strong, div'));
            for (const el of nodes) {
                if (!visible(el)) continue;
                const cls = (el.className || '').toString().toLowerCase();
                const id = (el.id || '').toLowerCase();
                const aria = (el.getAttribute('aria-label') || '').toLowerCase();
                const joined = cls + ' ' + id + ' ' + aria;
                const text = (el.innerText || el.textContent || '').trim();
                if (joined.includes('tag') || text.startsWith('#') || text.includes('삭제')) {
                    add(text.replace(/삭제/g, ''));
                }
            }
            return out;
        """) or []
        return [str(t).strip() for t in tags if str(t).strip() and not is_noise_tag_value(t)]
    except Exception:
        return []


def verify_tistory_tags_input(driver, expected_tags, min_ratio=0.6):
    expected = [t.strip() for t in (expected_tags or []) if t and str(t).strip()]
    if not expected:
        return True, []

    actual = collect_current_tistory_tags(driver)
    actual_keys = {re.sub(r"\s+", "", t).lower() for t in actual}
    matched = [
        t for t in expected
        if re.sub(r"\s+", "", t).lower() in actual_keys
    ]
    required = max(1, min(len(expected), int(len(expected) * min_ratio + 0.999)))
    ok = len(matched) >= required
    print(f"태그 입력 확인: {len(matched)}/{len(expected)}개")
    return ok, actual


def input_tags(driver, tags_text):
    expected_tags = tag_list_from_text(tags_text, limit=10)
    tags_text = ", ".join(expected_tags)

    """
    HTML 하단에서 추출한 태그를 티스토리 태그 입력란에 붙여넣기.
    stale element 방지를 위해 JS 방식 우선 사용.
    """
    if not tags_text:
        print("추출된 태그 없음 - 건너뜀")
        return False

    driver.switch_to.default_content()
    time.sleep(1)

    tag_elem = safe_find(driver, [
        '//*[@id="tagText"]',
        '//input[@name="tagText"]',
        '//input[contains(@placeholder,"태그")]',
        '//input[contains(@class,"tf_g") and contains(@placeholder,"태그")]'
    ], timeout=5)

    if tag_elem is None:
        print("태그 입력칸 못찾음 - 건너뜀")
        return False

    preview = tags_text[:80] + ("..." if len(tags_text) > 80 else "")

    try:
        driver.execute_script(
            """
            const el = arguments[0];
            const value = arguments[1];

            el.scrollIntoView({block:'center'});
            el.focus();

            const setter = Object.getOwnPropertyDescriptor(
                window.HTMLInputElement.prototype,
                'value'
            ).set;

            setter.call(el, value);

            el.dispatchEvent(new Event('input', {bubbles:true}));
            el.dispatchEvent(new Event('change', {bubbles:true}));
            el.dispatchEvent(new KeyboardEvent('keydown', {bubbles:true, key:'Enter'}));
            el.dispatchEvent(new KeyboardEvent('keyup', {bubbles:true, key:'Enter'}));
            """,
            tag_elem,
            tags_text
        )

        time.sleep(0.8)
        ok, _ = verify_tistory_tags_input(driver, expected_tags)
        if ok:
            print("태그 입력 완료:", preview)
            return True
        print("태그 JS 입력 후 검증 부족 - 키보드 방식 재시도")

    except Exception:
        pass

    try:
        pyperclip.copy(tags_text)

        tag_elem = safe_find(driver, [
            '//*[@id="tagText"]',
            '//input[@name="tagText"]',
            '//input[contains(@placeholder,"태그")]'
        ], timeout=3)

        if tag_elem is None:
            print("태그 재탐색 실패 - 건너뜀")
            return False

        tag_elem.click()
        time.sleep(0.3)
        tag_elem.send_keys(Keys.CONTROL, "a")
        tag_elem.send_keys(Keys.DELETE)
        tag_elem.send_keys(Keys.CONTROL, "v")
        time.sleep(0.05)

        try:
            tag_elem = safe_find(driver, [
                '//*[@id="tagText"]',
                '//input[@name="tagText"]',
                '//input[contains(@placeholder,"태그")]'
            ], timeout=2)

            if tag_elem:
                tag_elem.send_keys(Keys.ENTER)
        except Exception:
            pass

        time.sleep(0.8)
        ok, _ = verify_tistory_tags_input(driver, expected_tags)
        if ok:
            print("태그 입력 완료:", preview)
            return True
        print("태그 입력 검증 실패:", preview)
        return False

    except Exception as e:
        print("태그 입력 실패 - 건너뜀:", str(e)[:100])
        return False



# =========================================================
# 홈주제 선택
# =========================================================

def select_home_topic_health(driver, topic_text=None):
    """
    홈주제 선택 강화 버전.
    - 발행 레이어가 열린 상태에서만 실행
    - 홈주제 버튼 클릭 후 열린 드롭다운 메뉴 전체 탐색
    - exact match '건강' 우선, 안 되면 '건강' 포함 항목 클릭
    - 메뉴 안에서 여러 번 스크롤하며 찾음
    - 실패해도 전체 예약은 진행하되, debug_home_topic_short.txt 저장
    """
    driver.switch_to.default_content()

    target = str(topic_text).strip() if topic_text is not None and str(topic_text).strip() else "건강"

    def debug_short(reason):
        try:
            path = get_debug_path("debug_home_topic_short.txt")
            info = driver.execute_script("""
                const rows = [];
                const nodes = Array.from(document.querySelectorAll(
                    '.ReactModal__Content.editor_layer, .ReactModal__Content, .mce-floatpanel, .mce-menu, .mce-menu-item, button, a, li, span, div[role="button"]'
                ));

                for (const el of nodes) {
                    const r = el.getBoundingClientRect();
                    const t = (el.innerText || el.textContent || '').trim();
                    const cls = (el.className || '').toString();
                    const id = el.id || '';

                    if (!t) continue;
                    if (r.width <= 0 || r.height <= 0) continue;
                    if (r.width > 900 || r.height > 800) continue;

                    rows.push({
                        tag: el.tagName,
                        id,
                        cls,
                        text: t.slice(0, 120),
                        x: Math.round(r.x),
                        y: Math.round(r.y),
                        w: Math.round(r.width),
                        h: Math.round(r.height)
                    });
                }

                return rows;
            """)

            with open(path, "w", encoding="utf-8") as f:
                f.write("REASON: " + str(reason) + "\n")
                f.write("TARGET: " + str(target) + "\n")
                f.write("=" * 80 + "\n")
                for row in info:
                    f.write(str(row) + "\n")

            print("홈주제 짧은 디버그 저장:", path)
        except Exception:
            pass

    def modal_visible():
        try:
            return is_publish_modal_visible(driver)
        except Exception:
            try:
                return bool(driver.execute_script("""
                    const modal = document.querySelector('.ReactModal__Content.editor_layer')
                               || document.querySelector('.ReactModal__Content');

                    if (!modal) return false;

                    const r = modal.getBoundingClientRect();
                    const text = modal.innerText || '';

                    return r.width > 0 && r.height > 0 && text.includes('홈주제');
                """))
            except Exception:
                return False

    def close_html_menu():
        try:
            close_html_mode_menu_fast(driver)
        except Exception:
            pass

    def is_selected():
        try:
            return bool(driver.execute_script("""
                const target = arguments[0];
                const modal = document.querySelector('.ReactModal__Content.editor_layer')
                           || document.querySelector('.ReactModal__Content');

                if (!modal) return false;

                const text = modal.innerText || '';
                const idx = text.indexOf('홈주제');

                if (idx < 0) return false;

                const area = text.slice(idx, idx + 150);

                return area.includes(target) && !area.includes('선택 안 함');
            """, target))
        except Exception:
            return False

    if not modal_visible():
        print("홈주제 스킵: 발행 레이어가 화면에 없음")
        return False

    close_html_menu()

    if is_selected():
        print("홈주제 이미 선택됨:", target)
        return True

    # 홈주제 버튼 클릭
    try:
        clicked = driver.execute_script("""
            const modal = document.querySelector('.ReactModal__Content.editor_layer')
                       || document.querySelector('.ReactModal__Content');

            if (!modal) return '';

            function visible(el) {
                const r = el.getBoundingClientRect();
                return r.width > 0 && r.height > 0;
            }

            const nodes = Array.from(modal.querySelectorAll('button, div[role="button"], a, div, span'));

            let candidates = [];

            for (const el of nodes) {
                const t = (el.innerText || el.textContent || '').trim();
                const cls = (el.className || '').toString();
                const r = el.getBoundingClientRect();

                if (!visible(el)) continue;
                if (r.width > 360 || r.height > 140) continue;

                // 홈주제 버튼: 선택 안 함더보기
                if (t.includes('선택 안 함') && !t.includes('댓글')) {
                    candidates.push({
                        el,
                        text:t,
                        tag:el.tagName,
                        area:r.width*r.height,
                        x:r.x,
                        y:r.y
                    });
                }
            }

            candidates.sort((a,b) => {
                const ab = a.tag === 'BUTTON' ? 0 : 1;
                const bb = b.tag === 'BUTTON' ? 0 : 1;
                if (ab !== bb) return ab - bb;
                return a.area - b.area || a.y - b.y;
            });

            if (!candidates.length) return '';

            const item = candidates[0];
            item.el.scrollIntoView({block:'center'});
            item.el.click();

            return item.text + ' @ ' + Math.round(item.x) + ',' + Math.round(item.y);
        """)

        if clicked:
            print("홈주제 버튼 클릭:", str(clicked).replace("\n", " ")[:100])
            time.sleep(0.2)
        else:
            print("홈주제 버튼 못찾음")
            debug_short("topic_button_not_found")
            return False

    except Exception as e:
        print("홈주제 버튼 클릭 실패:", str(e)[:100])
        debug_short("topic_button_click_exception")
        return False

    def click_option():
        """
        열린 홈주제 메뉴에서 항목 클릭.
        1순위 exact: 건강
        2순위 contains: 건강 포함
        """
        try:
            result = driver.execute_script("""
                const target = arguments[0];

                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }

                function badText(t) {
                    return (
                        t.includes('HTML') ||
                        t.includes('마크다운') ||
                        t.includes('기본모드') ||
                        t.includes('댓글') ||
                        t.includes('선택 안 함') ||
                        t.includes('더보기')
                    );
                }

                const nodes = Array.from(document.querySelectorAll(
                    '.mce-floatpanel .mce-menu-item, .mce-menu .mce-menu-item, .mce-menu-item, [role="option"], [role="menuitem"], li, button, a, div[role="button"], span'
                ));

                let exact = [];
                let contains = [];

                for (const el of nodes) {
                    const raw = (el.innerText || el.textContent || '').trim();
                    const t = raw.replace(/\\u00a0/g, ' ').trim();
                    const cls = (el.className || '').toString().toLowerCase();
                    const id = (el.id || '').toLowerCase();
                    const r = el.getBoundingClientRect();

                    if (!t) continue;
                    if (!visible(el)) continue;

                    if (cls.includes('codemirror') || cls.includes('cm-') || cls.includes('tag') || id.includes('tag')) continue;
                    if (id.includes('editor-mode')) continue;
                    if (badText(t)) continue;

                    // 큰 컨테이너 제외
                    if (r.width > 600 || r.height > 180) continue;

                    // 메뉴 또는 floating panel 근처 항목만 우선
                    const inMenu = !!el.closest('.mce-floatpanel, .mce-menu, [role="listbox"], [role="menu"]');

                    const item = {
                        el,
                        text:t,
                        inMenu,
                        area:r.width*r.height,
                        x:r.x,
                        y:r.y
                    };

                    const normTarget = target.replace(/^[-–—ㆍ·•\\s]+/, '').trim();
                    const normText = t.replace(/^[-–—ㆍ·•\\s]+/, '').trim();

                    // 티스토리 홈주제는 '-건강'처럼 앞에 하이픈이 붙는 경우가 있음
                    if (t === target || t === '-' + target || normText === normTarget) {
                        exact.push(item);
                    } else if (t.includes(target) || normText.includes(normTarget)) {
                        contains.push(item);
                    }
                }

                exact.sort((a,b) => (b.inMenu - a.inMenu) || a.area - b.area || a.y - b.y);
                contains.sort((a,b) => (b.inMenu - a.inMenu) || a.area - b.area || a.y - b.y);

                const item = exact[0] || contains[0];

                if (!item) return '';

                item.el.scrollIntoView({block:'center'});
                item.el.click();

                return item.text + ' @ ' + Math.round(item.x) + ',' + Math.round(item.y);
            """, target)

            if result:
                print("홈주제 선택 완료:", str(result).replace("\n", " ")[:100])
                time.sleep(0.15)
                return True
        except Exception as e:
            print("홈주제 항목 클릭 예외:", str(e)[:100])

        return False

    # 바로 보이면 클릭
    if click_option():
        return True

    # 안 보이면 드롭다운 메뉴 영역을 직접 스크롤하면서 재탐색
    for idx, delta in enumerate([350, 700, 1050, 1400, -700], start=1):
        try:
            driver.execute_script("""
                const delta = arguments[0];

                const panels = Array.from(document.querySelectorAll(
                    '.mce-floatpanel.mce-menu, .mce-floatpanel, .mce-menu, [role="listbox"], [role="menu"]'
                ));

                for (const p of panels) {
                    const r = p.getBoundingClientRect();
                    const t = (p.innerText || p.textContent || '').trim();

                    if (r.width <= 0 || r.height <= 0) continue;
                    if (t.includes('기본모드') && t.includes('HTML')) continue;

                    p.scrollTop += delta;

                    for (const el of Array.from(p.querySelectorAll('*'))) {
                        if (el.scrollHeight > el.clientHeight) {
                            el.scrollTop += delta;
                        }
                    }

                    const x = Math.round(r.left + r.width / 2);
                    const y = Math.round(r.top + Math.min(r.height - 10, Math.max(20, r.height * 0.75)));
                    const wheelTarget = document.elementFromPoint(x, y) || p;

                    const ev = new WheelEvent('wheel', {
                        bubbles:true,
                        cancelable:true,
                        deltaY:delta,
                        clientX:x,
                        clientY:y
                    });

                    wheelTarget.dispatchEvent(ev);
                    p.dispatchEvent(ev);

                    break;
                }
            """, delta)

            time.sleep(0.12)

            if click_option():
                return True

        except Exception:
            pass

    print("홈주제 선택 실패 - 계속 진행:", target, "/ 메뉴 항목이 -건강 형태인지 확인")
    debug_short("topic_option_not_found_after_scroll")
    return False


# =========================================================
# 대표 이미지 업로드
# =========================================================

def upload_thumbnail(driver, thumb_path):
    """
    대표이미지 업로드 고속 버전.
    file input에 send_keys 성공하면 확인/적용 버튼 탐색 없이 바로 다음 단계로 진행.
    """
    if not thumb_path or not os.path.exists(thumb_path):
        print("대표이미지 파일 없음 - 건너뜀")
        return False

    driver.switch_to.default_content()
    prepare_file_upload_automation(driver, thumb_path)
    time.sleep(0.05)

    def try_file_inputs_fast():
        file_inputs = driver.find_elements(By.XPATH, '//input[@type="file"]')

        if not file_inputs:
            return False

        print("file input 개수:", len(file_inputs))

        for idx, inp in enumerate(file_inputs):
            try:
                try:
                    driver.execute_script(
                        """
                        const el = arguments[0];
                        el.removeAttribute('hidden');
                        el.style.display = 'block';
                        el.style.visibility = 'visible';
                        el.style.opacity = 1;
                        el.style.width = '1px';
                        el.style.height = '1px';
                        """,
                        inp
                    )
                except Exception:
                    pass

                inp.send_keys(thumb_path)

                # 기존 4초/1초 대기 제거. 파일 선택 이벤트만 잠깐 기다림.
                time.sleep(0.05)
                close_native_file_dialogs("thumbnail_send_keys")

                print("대표이미지 파일 업로드 완료:", thumb_path)
                clear_file_upload_automation(driver)

                # 여기서 확인/적용/완료 버튼 찾지 않고 바로 다음 단계로 진행
                return True

            except Exception as e:
                print(f"file input {idx} 업로드 실패:", str(e)[:100])

        return False

    # 1) 현재 발행 레이어 안 file input 바로 사용
    if try_file_inputs_fast():
        return True

    # 2) 대표/썸네일/이미지 버튼을 짧게만 눌러보고 재시도
    quick_texts = ["대표", "썸네일", "이미지", "사진", "업로드", "파일"]

    for text in quick_texts:
        try:
            clicked = safe_click(driver, [
                f'//button[contains(.,"{text}")]',
                f'//a[contains(.,"{text}")]',
                f'//*[self::button or self::a or @role="button"][contains(.,"{text}")]'
            ], timeout=0.5)

            if clicked:
                print("대표이미지 관련 버튼 클릭:", text)
                time.sleep(0.05)
                if getattr(driver, "_filechooser_upload_used", False):
                    print("대표이미지 파일 선택창 이벤트로 업로드 처리 완료:", thumb_path)
                    clear_file_upload_automation(driver)
                    return True
                close_native_file_dialogs("after_thumbnail_button_click")

                if try_file_inputs_fast():
                    return True

        except Exception:
            pass

    # 3) 실패해도 전체 발행은 계속
    clear_file_upload_automation(driver)
    print("대표이미지 file input 못찾음 - 건너뜀")
    return False


# =========================================================
# 예약 발행
# =========================================================


def is_publish_modal_visible(driver):
    """
    실제 화면에 보이는 티스토리 발행 레이어인지 확인.
    숨은 ReactModal이나 빈 modal은 제외.
    """
    try:
        return bool(driver.execute_script("""
            const modals = Array.from(document.querySelectorAll(
                '.ReactModal__Content.editor_layer, .ReactModal__Content'
            ));

            for (const m of modals) {
                const r = m.getBoundingClientRect();
                const text = (m.innerText || m.textContent || '').trim();

                if (r.width <= 0 || r.height <= 0) continue;

                if (
                    text.includes('발행정보') ||
                    text.includes('홈주제') ||
                    text.includes('예약') ||
                    text.includes('공개') ||
                    text.includes('비공개')
                ) {
                    return true;
                }
            }

            return false;
        """))
    except Exception:
        return False


def close_html_mode_menu_fast(driver):
    """
    HTML더보기 메뉴가 남아 있으면 빠르게 닫는다.
    """
    try:
        driver.execute_script("""
            for (const p of document.querySelectorAll('.mce-floatpanel.mce-menu, .mce-menu')) {
                const t = (p.innerText || p.textContent || '').trim();

                if (t.includes('기본모드') && t.includes('HTML')) {
                    p.style.display = 'none';
                    p.classList.remove('mce-in');
                }
            }

            for (const el of document.querySelectorAll('.mce-opened')) {
                const t = (el.innerText || el.textContent || '').trim();

                if (t.includes('HTML') || t.includes('더보기')) {
                    el.classList.remove('mce-opened');
                }
            }
        """)
    except Exception:
        pass



# =========================================================
# 발행 레이어 확인 helper
# =========================================================
def is_publish_modal_visible(driver):
    """
    실제 화면에 보이는 티스토리 발행 레이어인지 확인.
    숨은 ReactModal이나 HTML 편집기 화면은 제외.
    """
    try:
        return bool(driver.execute_script("""
            const modals = Array.from(document.querySelectorAll(
                '.ReactModal__Content.editor_layer, .ReactModal__Content'
            ));

            for (const m of modals) {
                const r = m.getBoundingClientRect();
                const text = (m.innerText || m.textContent || '').trim();

                if (r.width <= 0 || r.height <= 0) continue;

                if (
                    text.includes('발행정보') ||
                    text.includes('홈주제') ||
                    text.includes('예약') ||
                    text.includes('공개') ||
                    text.includes('비공개')
                ) {
                    return true;
                }
            }

            return false;
        """))
    except Exception:
        return False


def close_html_mode_menu_fast(driver):
    """
    HTML더보기 메뉴가 남아 있으면 빠르게 닫는다.
    """
    try:
        driver.execute_script("""
            for (const p of document.querySelectorAll('.mce-floatpanel.mce-menu, .mce-menu')) {
                const t = (p.innerText || p.textContent || '').trim();

                if (t.includes('기본모드') && t.includes('HTML')) {
                    p.style.display = 'none';
                    p.classList.remove('mce-in');
                }
            }

            for (const el of document.querySelectorAll('.mce-opened')) {
                const t = (el.innerText || el.textContent || '').trim();

                if (t.includes('HTML') || t.includes('더보기')) {
                    el.classList.remove('mce-opened');
                }
            }
        """)
    except Exception:
        pass


def open_publish_layer(driver):
    """
    발행 레이어 열기 고속/검증 버전.
    helper NameError가 나지 않도록 내부 fallback 포함.
    """
    driver.switch_to.default_content()

    def _modal_visible():
        try:
            return is_publish_modal_visible(driver)
        except NameError:
            try:
                return bool(driver.execute_script("""
                    const modals = Array.from(document.querySelectorAll(
                        '.ReactModal__Content.editor_layer, .ReactModal__Content'
                    ));

                    for (const m of modals) {
                        const r = m.getBoundingClientRect();
                        const text = (m.innerText || m.textContent || '').trim();

                        if (r.width <= 0 || r.height <= 0) continue;

                        if (
                            text.includes('발행정보') ||
                            text.includes('홈주제') ||
                            text.includes('예약') ||
                            text.includes('공개') ||
                            text.includes('비공개')
                        ) {
                            return true;
                        }
                    }

                    return false;
                """))
            except Exception:
                return False

    def _close_html_menu():
        try:
            close_html_mode_menu_fast(driver)
        except NameError:
            try:
                driver.execute_script("""
                    for (const p of document.querySelectorAll('.mce-floatpanel.mce-menu, .mce-menu')) {
                        const t = (p.innerText || p.textContent || '').trim();

                        if (t.includes('기본모드') && t.includes('HTML')) {
                            p.style.display = 'none';
                            p.classList.remove('mce-in');
                        }
                    }

                    for (const el of document.querySelectorAll('.mce-opened')) {
                        const t = (el.innerText || el.textContent || '').trim();

                        if (t.includes('HTML') || t.includes('더보기')) {
                            el.classList.remove('mce-opened');
                        }
                    }
                """)
            except Exception:
                pass

    if _modal_visible():
        return True

    _close_html_menu()

    def wait_modal_short(seconds=1.0):
        end_time = time.time() + seconds

        while time.time() < end_time:
            if _modal_visible():
                return True
            time.sleep(0.05)

        return False

    def click_complete_js():
        try:
            result = driver.execute_script("""
                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }

                const nodes = Array.from(document.querySelectorAll('button,a,div[role="button"],span'));

                let candidates = [];

                for (const el of nodes) {
                    const t = (el.innerText || el.textContent || '').trim();
                    const cls = (el.className || '').toString().toLowerCase();
                    const r = el.getBoundingClientRect();

                    if (!t) continue;
                    if (!visible(el)) continue;
                    if (r.width > 320 || r.height > 140) continue;
                    if (cls.includes('codemirror') || cls.includes('cm-')) continue;

                    if (t === '완료' || t === '발행' || t.includes('완료')) {
                        candidates.push({
                            el,
                            text:t,
                            area:r.width*r.height,
                            x:r.x,
                            y:r.y
                        });
                    }
                }

                candidates.sort((a,b) => a.area - b.area || b.x - a.x || b.y - a.y);

                for (const item of candidates) {
                    try {
                        item.el.scrollIntoView({block:'center'});
                        item.el.click();
                        return item.text + ' @ ' + Math.round(item.x) + ',' + Math.round(item.y);
                    } catch(e) {}
                }

                return '';
            """)

            if result:
                print("발행 레이어 열기 버튼 클릭:", str(result).replace("\n", " ")[:100])
                return True

        except Exception:
            pass

        return False

    # 현재 위치에서 완료 버튼 클릭
    click_complete_js()

    if wait_modal_short(1.0):
        print("발행 레이어 열기 완료")
        return True

    # 하단으로 이동 후 클릭
    try:
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        time.sleep(0.05)
    except Exception:
        pass

    _close_html_menu()
    click_complete_js()

    if wait_modal_short(1.0):
        print("발행 레이어 열기 완료")
        return True

    print("발행 레이어 열기 실패")
    return False


def click_reserve_option(driver):
    """
    '예약'이 들어간 전체 발행정보 폼을 클릭하지 않도록,
    텍스트가 정확히 '예약'인 작은 라벨/버튼만 클릭한다.
    """
    driver.switch_to.default_content()

    script = r"""
    function visible(el) {
        const r = el.getBoundingClientRect();
        return r.width > 0 && r.height > 0;
    }

    function score(el) {
        const r = el.getBoundingClientRect();
        const t = (el.innerText || el.textContent || '').trim();

        if (t.length > 20) return 999999;
        if (r.width > 220 || r.height > 80) return 999999;

        if (t === '예약') return 0;
        if (t.includes('예약')) return 10 + t.length;

        return 999999;
    }

    const selectors = ['label', 'button', 'a', 'li', 'span', 'div[role="button"]'];
    let candidates = [];

    for (const sel of selectors) {
        for (const el of document.querySelectorAll(sel)) {
            const t = (el.innerText || el.textContent || '').trim();
            if (!t.includes('예약')) continue;
            if (!visible(el)) continue;

            const s = score(el);
            if (s >= 999999) continue;

            candidates.push({el, s, t});
        }
    }

    candidates.sort((a, b) => a.s - b.s);

    for (const item of candidates) {
        try {
            item.el.scrollIntoView({block:'center'});
            item.el.click();
            return item.t;
        } catch(e) {}
    }

    return '';
    """

    try:
        result = driver.execute_script(script)

        if result:
            print("예약 옵션 정확히 클릭:", result)
            time.sleep(0.05)
            return True

    except Exception:
        pass

    clicked = safe_click(driver, [
        '//label[normalize-space()="예약"]',
        '//button[normalize-space()="예약"]',
        '//li[normalize-space()="예약"]',
        '//span[normalize-space()="예약"]',
        '//*[normalize-space()="예약"]/ancestor::label[1]',
        '//*[normalize-space()="예약"]/ancestor::button[1]',
        '//*[normalize-space()="예약"]/ancestor::li[1]',
        '//*[normalize-space()="예약"]/ancestor::*[@role="button"][1]'
    ], timeout=0.8)

    if clicked:
        print("예약 옵션 정확히 클릭 XPath")
        time.sleep(0.05)
        return True

    return False


def dump_reserve_debug(driver):
    debug_path = get_debug_path("debug_reserve_inputs.html")
    txt_path = get_debug_path("debug_reserve_inputs.txt")

    try:
        with open(debug_path, "w", encoding="utf-8") as f:
            f.write(driver.page_source)
    except Exception:
        pass

    try:
        info = driver.execute_script(r"""
        const nodes = Array.from(document.querySelectorAll('input, button, label, select, option, div[role="button"], li, span, a, td'));
        return nodes.map((el, i) => {
            const r = el.getBoundingClientRect();
            return {
                i,
                tag: el.tagName,
                id: el.id || '',
                name: el.getAttribute('name') || '',
                type: el.getAttribute('type') || '',
                cls: (el.className || '').toString(),
                text: ((el.innerText || el.textContent || '').trim()).slice(0,100),
                value: (el.value || '').slice(0,100),
                ph: el.getAttribute('placeholder') || '',
                visible: !!(r.width && r.height),
                w: Math.round(r.width),
                h: Math.round(r.height),
                x: Math.round(r.x),
                y: Math.round(r.y)
            }
        });
        """)

        with open(txt_path, "w", encoding="utf-8") as f:
            for item in info:
                f.write(str(item) + "\n")

    except Exception:
        pass

    print("예약 디버그 저장:", debug_path, txt_path)

    return debug_path


def set_input_value_js(driver, elem, value):
    driver.execute_script(
        """
        const el = arguments[0];
        const value = arguments[1];

        el.scrollIntoView({block:'center'});
        el.focus();

        const proto = el.tagName === 'TEXTAREA'
            ? window.HTMLTextAreaElement.prototype
            : window.HTMLInputElement.prototype;

        const setter = Object.getOwnPropertyDescriptor(proto, 'value').set;
        setter.call(el, value);

        el.dispatchEvent(new Event('input', {bubbles:true}));
        el.dispatchEvent(new Event('change', {bubbles:true}));
        el.dispatchEvent(new KeyboardEvent('keydown', {bubbles:true}));
        el.dispatchEvent(new KeyboardEvent('keyup', {bubbles:true}));
        """,
        elem,
        value
    )
    time.sleep(0.05)


def get_input_by_id(driver, element_id):
    try:
        elems = driver.find_elements(By.ID, element_id)
        if elems:
            return elems[0]
    except Exception:
        pass
    return None


def click_calendar_and_select_date(driver, dt):
    """
    예약 날짜 선택 안정화 버전.

    기존 문제:
    - 목표일 숫자를 먼저 클릭한 뒤 다음달로 이동해서, 6월 1일 예약인데 5월 1일을 먼저 누를 수 있음.
    - 다음달 버튼 탐색 범위가 넓어 오른쪽 '콘텐츠 변경 허용 안함'을 클릭할 수 있음.

    수정:
    - 달력 열기
    - 목표 월까지 먼저 다음달(>) 이동
    - 그 다음 목표 날짜 클릭
    - 다음달 버튼은 x <= 900, y 120~650 범위의 달력 영역에서만 찾음
    """
    driver.switch_to.default_content()

    target_year = int(dt.year)
    target_month = int(dt.month)
    target_day = int(dt.day)

    today = datetime.now().date()

    if dt.date() == today:
        print("예약 날짜가 오늘이라 날짜 선택 생략")
        return True

    def get_hour_rect():
        try:
            hour_elem = get_input_by_id(driver, "dateHour")
            if not hour_elem:
                return None

            return driver.execute_script(
                """
                const r = arguments[0].getBoundingClientRect();
                return {x:r.x, y:r.y, w:r.width, h:r.height, left:r.left, right:r.right, top:r.top, bottom:r.bottom};
                """,
                hour_elem
            )
        except Exception:
            return None

    def is_calendar_open():
        try:
            return bool(driver.execute_script(
                """
                const dayTexts = new Set(['1','2','3','4','5','6','7','8','9','10','11','12','13','14','15','16','17','18','19','20','21','22','23','24','25','26','27','28','29','30','31']);

                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }

                let count = 0;

                for (const el of Array.from(document.querySelectorAll('button,a,td,span,div[role="button"]'))) {
                    if (!visible(el)) continue;

                    const r = el.getBoundingClientRect();
                    const t = (el.innerText || el.textContent || '').trim();

                    // 달력은 왼쪽/중앙에 뜸. 오른쪽 CCL 영역 제외.
                    if (r.x > 900) continue;
                    if (r.y < 120 || r.y > 750) continue;
                    if (r.width > 90 || r.height > 90) continue;

                    if (dayTexts.has(t)) count += 1;
                }

                return count >= 10;
                """
            ))
        except Exception:
            return False

    def open_calendar():
        """
        dateHour 왼쪽의 발행일 영역을 클릭해서 달력을 연다.
        """
        hour_rect = get_hour_rect()

        if hour_rect:
            points = [
                (hour_rect["x"] - 220, hour_rect["y"] + hour_rect["h"] / 2),
                (hour_rect["x"] - 170, hour_rect["y"] + hour_rect["h"] / 2),
                (hour_rect["x"] - 120, hour_rect["y"] + hour_rect["h"] / 2),
                (hour_rect["x"] - 80, hour_rect["y"] + hour_rect["h"] / 2),
                (hour_rect["x"] - 40, hour_rect["y"] + hour_rect["h"] / 2),
            ]

            for x, y in points:
                try:
                    result = driver.execute_script(
                        """
                        const x = arguments[0];
                        const y = arguments[1];

                        const el = document.elementFromPoint(x, y);
                        if (!el) return '';

                        const text = (el.innerText || el.textContent || el.id || el.className || '').toString();
                        el.click();

                        return text;
                        """,
                        int(x),
                        int(y)
                    )

                    print("날짜 영역 좌표 클릭:", str(result).replace("\n", " ")[:80])
                    time.sleep(0.12)

                    if is_calendar_open():
                        return True

                except Exception:
                    pass

        # fallback: 발행일/날짜 텍스트 클릭
        try:
            result = driver.execute_script(
                """
                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }

                const nodes = Array.from(document.querySelectorAll('button,a,span,div[role="button"],label,div'));

                let candidates = [];

                for (const el of nodes) {
                    if (!visible(el)) continue;

                    const t = (el.innerText || el.textContent || '').trim();
                    const cls = (el.className || '').toString().toLowerCase();
                    const id = (el.id || '').toLowerCase();
                    const r = el.getBoundingClientRect();

                    if (r.width > 350 || r.height > 120) continue;

                    const joined = (t + ' ' + cls + ' ' + id).toLowerCase();

                    if (
                        t.includes('발행일') ||
                        t.includes('날짜') ||
                        joined.includes('calendar') ||
                        joined.includes('datepicker')
                    ) {
                        candidates.push({el, text:t || id || cls, area:r.width*r.height, x:r.x, y:r.y});
                    }
                }

                candidates.sort((a,b) => a.area - b.area || a.y - b.y);

                for (const item of candidates) {
                    try {
                        item.el.scrollIntoView({block:'center'});
                        item.el.click();
                        return item.text;
                    } catch(e) {}
                }

                return '';
                """
            )

            if result:
                print("날짜/달력 영역 클릭:", str(result).replace("\n", " ")[:80])
                time.sleep(0.12)
                return is_calendar_open()

        except Exception:
            pass

        return is_calendar_open()

    def click_next_month():
        """
        달력 안의 다음달 버튼만 클릭.
        오른쪽 CCL 영역을 피하기 위해 x > 900 후보는 전부 제외.
        """
        try:
            result = driver.execute_script(
                """
                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }

                let candidates = [];

                const nodes = Array.from(document.querySelectorAll('button,a,span,div[role="button"]'));

                for (const el of nodes) {
                    if (!visible(el)) continue;

                    const r = el.getBoundingClientRect();
                    const text = (el.innerText || el.textContent || '').trim();
                    const aria = (el.getAttribute('aria-label') || '').trim();
                    const title = (el.getAttribute('title') || '').trim();
                    const cls = (el.className || '').toString();

                    const joined = (text + ' ' + aria + ' ' + title + ' ' + cls).toLowerCase();

                    // 중요: 오른쪽 CCL/저작권/발행 옵션 영역 제외
                    if (r.x > 900) continue;
                    if (r.y < 120 || r.y > 650) continue;
                    if (r.width > 120 || r.height > 90) continue;

                    let score = 999;

                    if (aria.includes('다음날짜') || title.includes('다음날짜')) score = 0;
                    else if (aria.includes('다음') || title.includes('다음')) score = 1;
                    else if (joined.includes('next')) score = 2;
                    else if (text === '>' || text === '›' || text === '»') score = 3;

                    if (score < 999) {
                        candidates.push({
                            el,
                            text: text || aria || title || cls,
                            score,
                            x:r.x,
                            y:r.y,
                            area:r.width*r.height
                        });
                    }
                }

                candidates.sort((a,b) => a.score - b.score || b.x - a.x || a.y - b.y || a.area - b.area);

                for (const item of candidates) {
                    try {
                        item.el.scrollIntoView({block:'center'});
                        item.el.click();
                        return item.text + ' @ ' + Math.round(item.x) + ',' + Math.round(item.y);
                    } catch(e) {}
                }

                return '';
                """
            )

            if result:
                print("예약 달력 다음달 클릭:", str(result).replace("\n", " ")[:100])
                time.sleep(0.25)
                return True

        except Exception:
            pass

        # 좌표 fallback: 달력 날짜 숫자들의 오른쪽 위를 클릭
        try:
            result = driver.execute_script(
                """
                const nums = [];

                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }

                for (const el of Array.from(document.querySelectorAll('button,a,td,span,div[role="button"]'))) {
                    if (!visible(el)) continue;

                    const r = el.getBoundingClientRect();
                    const t = (el.innerText || el.textContent || '').trim();

                    if (!/^\\d{1,2}$/.test(t)) continue;
                    if (r.x > 900 || r.y < 120 || r.y > 750) continue;
                    if (r.width > 90 || r.height > 90) continue;

                    nums.push(r);
                }

                if (!nums.length) return '';

                const maxX = Math.max(...nums.map(r => r.right));
                const minY = Math.min(...nums.map(r => r.y));

                const x = Math.min(880, Math.round(maxX - 10));
                const y = Math.max(130, Math.round(minY - 45));

                const el = document.elementFromPoint(x, y);
                if (!el) return '';

                const text = (el.innerText || el.textContent || el.getAttribute('aria-label') || el.className || el.tagName).toString();
                el.click();

                return text + ' @ ' + x + ',' + y;
                """
            )

            if result:
                print("예약 달력 다음달 좌표 클릭:", str(result).replace("\n", " ")[:100])
                time.sleep(0.25)
                return True

        except Exception:
            pass

        return False

    def click_target_day():
        try:
            result = driver.execute_script(
                """
                const targetDay = String(arguments[0]);

                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }

                function bad(el) {
                    const cls = (el.className || '').toString().toLowerCase();
                    const ariaDisabled = (el.getAttribute('aria-disabled') || '').toLowerCase();

                    return el.disabled ||
                           ariaDisabled === 'true' ||
                           cls.includes('disabled') ||
                           cls.includes('outside') ||
                           cls.includes('other') ||
                           cls.includes('prev') ||
                           cls.includes('next-month') ||
                           cls.includes('unavailable');
                }

                let candidates = [];

                for (const el of Array.from(document.querySelectorAll('button,a,td,span,div[role="button"]'))) {
                    if (!visible(el)) continue;
                    if (bad(el)) continue;

                    const r = el.getBoundingClientRect();
                    const text = (el.innerText || el.textContent || '').trim();

                    if (text !== targetDay) continue;

                    // 달력 영역만. 오른쪽 옵션 영역 제외.
                    if (r.x > 900) continue;
                    if (r.y < 120 || r.y > 750) continue;
                    if (r.width > 90 || r.height > 90) continue;

                    candidates.push({
                        el,
                        text,
                        x:r.x,
                        y:r.y,
                        area:r.width*r.height
                    });
                }

                candidates.sort((a,b) => a.area - b.area || a.y - b.y || a.x - b.x);

                for (const item of candidates) {
                    try {
                        item.el.scrollIntoView({block:'center'});
                        item.el.click();
                        return item.text + ' @ ' + Math.round(item.x) + ',' + Math.round(item.y);
                    } catch(e) {}
                }

                return '';
                """,
                target_day
            )

            if result:
                print("예약 날짜 선택:", target_day, "/", str(result).replace("\n", " ")[:100])
                time.sleep(0.15)
                return True

        except Exception:
            pass

        return False

    if not open_calendar():
        return False

    # 핵심: 날짜 클릭보다 월 이동을 먼저 한다.
    now = datetime.now()
    months_diff = (target_year - now.year) * 12 + (target_month - now.month)

    if months_diff < 0:
        months_diff = 0

    if months_diff > 24:
        months_diff = 24

    for _ in range(months_diff):
        if not click_next_month():
            return False

    if click_target_day():
        return True

    return False


def reserve_time_values_match(dt, actual_hour, actual_minute):
    """
    티스토리 예약 시간 입력값 검증.
    다음을 모두 정상으로 인정:
    - actual_hour=13, actual_minute=00
    - actual_hour=13:00, actual_minute=
    - actual_hour=13:00, actual_minute=00
    - actual_hour=13, actual_minute=0
    """
    h = str(actual_hour or "").strip()
    m = str(actual_minute or "").strip()

    candidates = []

    if h and m:
        candidates.append(f"{h}:{m}")

    if h:
        candidates.append(h)

    joined = " ".join(candidates)

    # 13:00 형태가 있으면 우선 추출
    found = re.findall(r"(\d{1,2})\s*:\s*(\d{1,2})", joined)

    for hh, mm in found:
        try:
            if int(hh) == int(dt.hour) and int(mm) == int(dt.minute):
                return True
        except Exception:
            pass

    # 분리형 13 / 00
    try:
        if h.isdigit() and m.isdigit():
            return int(h) == int(dt.hour) and int(m) == int(dt.minute)
    except Exception:
        pass

    # h=13, m=00 같은데 h/m에 공백이나 기타 문자가 섞인 경우
    nums = re.findall(r"\d+", f"{h} {m}")

    if len(nums) >= 2:
        try:
            return int(nums[0]) == int(dt.hour) and int(nums[1]) == int(dt.minute)
        except Exception:
            pass

    return False


def set_reserve_hour_minute(driver, dt):
    """
    예약 시간 입력 최종 안정화 버전.

    문제:
    - 티스토리 시간 input은 React controlled input이라
      JS로 value만 바꾸면 잠시 후 현재시간으로 되돌아갈 수 있음.

    해결:
    - native value setter 사용
    - React _valueTracker 갱신
    - input/change/blur 이벤트 발생
    - 입력 후 1초 동안 값이 유지되는지 확인
    - 되돌아가면 최대 3회 재입력
    """
    hour_display = str(dt.hour).zfill(2)
    minute_display = str(dt.minute).zfill(2)

    # input[type=number]는 09보다 9가 안정적일 때가 있음
    hour_plain = str(dt.hour)
    minute_plain = str(dt.minute)

    def parse_pair(h_val, m_val):
        h_val = str(h_val or "").strip()
        m_val = str(m_val or "").strip()

        m = re.search(r"(\d{1,2})\s*:\s*(\d{1,2})", f"{h_val} {m_val}")
        if m:
            return int(m.group(1)), int(m.group(2))

        nums = re.findall(r"\d+", f"{h_val} {m_val}")
        if len(nums) >= 2:
            return int(nums[0]), int(nums[1])

        if len(nums) == 1 and dt.minute == 0:
            return int(nums[0]), 0

        return None, None

    def is_match(h_val, m_val):
        ah, am = parse_pair(h_val, m_val)
        return ah == dt.hour and am == dt.minute

    def get_val(elem):
        try:
            return str(elem.get_attribute("value") or "").strip()
        except Exception:
            return ""

    def find_inputs():
        driver.switch_to.default_content()

        h = get_input_by_id(driver, "dateHour")
        m = get_input_by_id(driver, "dateMinute")

        if h:
            return h, m

        try:
            items = driver.execute_script("""
                const modal = document.querySelector('.ReactModal__Content.editor_layer')
                           || document.querySelector('.ReactModal__Content')
                           || document.body;

                function visible(el) {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                }

                const result = [];

                for (const el of Array.from(modal.querySelectorAll('input'))) {
                    if (!visible(el)) continue;

                    const id = (el.id || '').toLowerCase();
                    const name = (el.getAttribute('name') || '').toLowerCase();
                    const type = (el.getAttribute('type') || '').toLowerCase();

                    if (
                        id.includes('datehour') ||
                        name.includes('datehour') ||
                        id.includes('dateminute') ||
                        name.includes('dateminute') ||
                        type === 'time'
                    ) {
                        result.push(el);
                    }
                }

                if (result.length) return result;

                for (const el of Array.from(modal.querySelectorAll('input[type="number"]'))) {
                    if (visible(el)) result.push(el);
                }

                return result;
            """)

            if not items:
                return None, None

            h = None
            m = None

            for inp in items:
                iid = (inp.get_attribute("id") or "").lower()
                name = (inp.get_attribute("name") or "").lower()
                typ = (inp.get_attribute("type") or "").lower()

                if typ == "time":
                    return inp, None

                if "datehour" in iid or "datehour" in name:
                    h = inp
                elif "dateminute" in iid or "dateminute" in name:
                    m = inp

            if h:
                return h, m

            if len(items) >= 2:
                return items[0], items[1]

            return items[0], None

        except Exception:
            return None, None

    def react_force_set(elem, value):
        """
        React controlled input 안정 입력.
        _valueTracker를 갱신하지 않으면 화면 값이 다시 되돌아갈 수 있음.
        """
        if elem is None:
            return False

        try:
            driver.execute_script("""
                const el = arguments[0];
                const value = String(arguments[1]);

                el.scrollIntoView({block:'center'});
                el.focus();

                const proto = window.HTMLInputElement.prototype;
                const setter = Object.getOwnPropertyDescriptor(proto, 'value').set;

                function fire(type) {
                    el.dispatchEvent(new Event(type, {bubbles:true}));
                }

                function key(type, key) {
                    el.dispatchEvent(new KeyboardEvent(type, {
                        bubbles:true,
                        cancelable:true,
                        key:key || '',
                        code:key || ''
                    }));
                }

                // 1) 기존 값 삭제
                const oldValue = el.value;
                setter.call(el, '');

                if (el._valueTracker) {
                    el._valueTracker.setValue(oldValue);
                }

                fire('input');
                fire('change');

                // 2) 새 값 입력
                const beforeValue = el.value;
                setter.call(el, value);

                if (el._valueTracker) {
                    el._valueTracker.setValue(beforeValue);
                }

                key('keydown', value);
                fire('beforeinput');
                fire('input');
                fire('change');
                key('keyup', value);

                // 3) 포커스 아웃으로 내부 상태 확정
                el.blur();
                fire('blur');
            """, elem, value)
            time.sleep(0.08)
            return True
        except Exception:
            return False

    def set_pair_once(hour_elem, minute_elem):
        # number input에는 9/0이 더 안정적일 수 있어서 plain 값 사용
        try:
            h_type = (hour_elem.get_attribute("type") or "").lower()
        except Exception:
            h_type = ""

        hour_value = hour_plain if h_type == "number" else hour_display

        if minute_elem is not None:
            try:
                m_type = (minute_elem.get_attribute("type") or "").lower()
            except Exception:
                m_type = ""

            minute_value = minute_plain if m_type == "number" else minute_display
        else:
            minute_value = ""

        # 분 → 시 순서로 비우고, 시 → 분 순서로 입력
        if minute_elem is not None:
            react_force_set(minute_elem, "")
        react_force_set(hour_elem, "")

        react_force_set(hour_elem, hour_value)

        if minute_elem is not None:
            react_force_set(minute_elem, minute_value)

        # 문서/모달에도 change 전달
        try:
            driver.execute_script("""
                const modal = document.querySelector('.ReactModal__Content.editor_layer')
                           || document.querySelector('.ReactModal__Content');

                document.dispatchEvent(new Event('input', {bubbles:true}));
                document.dispatchEvent(new Event('change', {bubbles:true}));

                if (modal) {
                    modal.dispatchEvent(new Event('input', {bubbles:true}));
                    modal.dispatchEvent(new Event('change', {bubbles:true}));
                }

                if (document.activeElement) {
                    document.activeElement.blur();
                }
            """)
        except Exception:
            pass

    hour_elem, minute_elem = find_inputs()

    if hour_elem is None:
        return False, "", ""

    # input[type=time] 한 칸형 처리
    try:
        hour_type = (hour_elem.get_attribute("type") or "").lower()
    except Exception:
        hour_type = ""

    if minute_elem is None or hour_type == "time":
        target = f"{hour_display}:{minute_display}" if hour_type == "time" else hour_plain

        for attempt in range(3):
            react_force_set(hour_elem, target)
            actual_hour = get_val(hour_elem)
            actual_minute = ""

            print("예약 시간 입력값:", actual_hour, actual_minute)

            if is_match(actual_hour, actual_minute):
                time.sleep(0.1)
                actual_hour = get_val(hour_elem)

                if is_match(actual_hour, actual_minute):
                    return True, actual_hour, actual_minute

        return False, get_val(hour_elem), ""

    # 분리형 처리: 값이 되돌아가는지 안정화 확인
    last_hour = ""
    last_minute = ""

    for attempt in range(3):
        set_pair_once(hour_elem, minute_elem)

        actual_hour = get_val(hour_elem)
        actual_minute = get_val(minute_elem)
        last_hour, last_minute = actual_hour, actual_minute

        print("예약 시간 입력값:", actual_hour, actual_minute)

        if not is_match(actual_hour, actual_minute):
            continue

        # 티스토리 스크립트가 되돌리는지 기다렸다가 다시 확인
        time.sleep(0.1)

        stable_hour = get_val(hour_elem)
        stable_minute = get_val(minute_elem)
        last_hour, last_minute = stable_hour, stable_minute

        print("예약 시간 확인:", stable_hour, stable_minute)

        if is_match(stable_hour, stable_minute):
            return True, stable_hour, stable_minute

        print(
            "예약 시간 불일치 - 재입력:",
            f"{stable_hour}:{stable_minute}",
            "→",
            f"{hour_display}:{minute_display}"
        )

    return False, last_hour, last_minute


def get_reserve_time_values(driver):
    """
    현재 예약 시간 input 값을 읽는다.
    """
    driver.switch_to.default_content()

    hour_val = ""
    minute_val = ""

    try:
        h = get_input_by_id(driver, "dateHour")
        if h:
            hour_val = str(h.get_attribute("value") or "").strip()
    except Exception:
        pass

    try:
        m = get_input_by_id(driver, "dateMinute")
        if m:
            minute_val = str(m.get_attribute("value") or "").strip()
    except Exception:
        pass

    return hour_val, minute_val


def final_verify_and_fix_reserve_time(driver, dt):
    """
    예약 발행 직전 시간 최종 확인.
    시간이 정상 유지되므로 긴 안정화 대기 없이 바로 확인한다.
    """
    target_hour = str(dt.hour).zfill(2)
    target_minute = str(dt.minute).zfill(2)

    actual_hour, actual_minute = get_reserve_time_values(driver)

    if reserve_time_values_match(dt, actual_hour, actual_minute):
        print("예약 시간 최종 확인 완료:", f"{actual_hour}:{actual_minute}")
        return True

    print(
        "예약 시간 최종 확인 불일치 - 재입력:",
        f"현재 {actual_hour}:{actual_minute}",
        "→",
        f"{target_hour}:{target_minute}"
    )

    time_ok, actual_hour, actual_minute = set_reserve_hour_minute(driver, dt)

    actual_hour, actual_minute = get_reserve_time_values(driver)

    if time_ok and reserve_time_values_match(dt, actual_hour, actual_minute):
        print("예약 시간 최종 재입력 완료:", f"{actual_hour}:{actual_minute}")
        return True

    print("예약 시간 최종 확인 실패:", f"{actual_hour}:{actual_minute}")
    return False



# =========================================================
# 캡챠 / 보안 인증 대기
# =========================================================

CAPTCHA_WAIT_SECONDS = 30 * 60  # 캡챠가 뜨면 최대 30분 대기


def is_bad_request_screen_visible(driver):
    """Return True when a visible publish/security iframe shows HTTP Bad Request."""
    bad_words = ("bad request", "400 bad request", "http error 400")

    def has_bad_request_text(text):
        lower = str(text or "").lower()
        return any(word in lower for word in bad_words)

    try:
        driver.switch_to.default_content()
        text = driver.execute_script("return (document.body && document.body.innerText) || '';") or ""
        if has_bad_request_text(text):
            return True
    except Exception:
        pass

    try:
        driver.switch_to.default_content()
        for iframe in driver.find_elements(By.TAG_NAME, "iframe"):
            try:
                driver.switch_to.frame(iframe)
                text = driver.execute_script("return (document.body && document.body.innerText) || '';") or ""
                driver.switch_to.default_content()
                if has_bad_request_text(text):
                    return True
            except Exception:
                driver.switch_to.default_content()
    except Exception:
        pass

    driver.switch_to.default_content()
    return False


def is_captcha_or_security_check_visible(driver):
    """
    티스토리/카카오/보안 인증/캡챠 화면 감지.
    자동으로 풀지는 않고, 사용자가 브라우저에서 직접 인증할 때까지 대기하는 용도.
    """
    driver.switch_to.default_content()

    if is_bad_request_screen_visible(driver):
        return False

    try:
        text = driver.execute_script("return (document.body && document.body.innerText) || '';") or ""
        text_lower = text.lower()

        keywords = [
            "captcha", "recaptcha", "hcaptcha",
            "보안 확인", "보안인증", "보안 인증",
            "사람인지", "로봇", "자동화", "비정상적인 접근",
            "인증을 완료", "인증 완료", "보안문자", "자동 등록 방지"
        ]

        if any(k.lower() in text_lower for k in keywords):
            return True
    except Exception:
        pass

    # iframe src/title/name 안의 captcha/recaptcha/hcaptcha 확인
    try:
        for fr in driver.find_elements(By.TAG_NAME, "iframe"):
            src = (fr.get_attribute("src") or "").lower()
            title = (fr.get_attribute("title") or "").lower()
            name = (fr.get_attribute("name") or "").lower()
            joined = src + " " + title + " " + name

            if any(k in joined for k in ["captcha", "recaptcha", "hcaptcha", "challenge"]):
                return True
    except Exception:
        pass

    # 보이는 DOM 요소의 id/class/aria-label 기반 감지
    try:
        found = driver.execute_script(r"""
            function visible(el) {
                const r = el.getBoundingClientRect();
                return r.width > 0 && r.height > 0;
            }

            const keys = ['captcha', 'recaptcha', 'hcaptcha', 'challenge', 'security', 'verify'];
            const nodes = Array.from(document.querySelectorAll('*'));

            for (const el of nodes) {
                if (!visible(el)) continue;

                const id = (el.id || '').toLowerCase();
                const cls = (el.className || '').toString().toLowerCase();
                const aria = (el.getAttribute('aria-label') || '').toLowerCase();
                const title = (el.getAttribute('title') || '').toLowerCase();
                const text = (el.innerText || el.textContent || '').toLowerCase();
                const joined = id + ' ' + cls + ' ' + aria + ' ' + title + ' ' + text;

                if (keys.some(k => joined.includes(k))) return true;
                if (joined.includes('보안') && (joined.includes('확인') || joined.includes('인증'))) return true;
                if (joined.includes('사람인지') || joined.includes('로봇')) return true;
            }

            return false;
        """)

        if found:
            return True
    except Exception:
        pass

    return False


def wait_until_captcha_solved(driver, context="", timeout=CAPTCHA_WAIT_SECONDS):
    """
    캡챠/보안 인증이 보이면 사용자가 직접 인증 완료할 때까지 대기한다.
    인증 화면이 없으면 바로 True 반환.
    """
    driver.switch_to.default_content()

    if not is_captcha_or_security_check_visible(driver):
        return False

    label = f" ({context})" if context else ""
    print(f"캡챠/보안 인증 감지{label} - 열린 크롬에서 직접 인증하면 자동으로 이어서 진행합니다.")

    start = time.time()
    last_notice = 0

    while True:
        try:
            driver.switch_to.default_content()
        except Exception:
            pass

        if not is_captcha_or_security_check_visible(driver):
            time.sleep(1.0)
            print("캡챠/보안 인증 완료 감지 - 계속 진행")
            return True

        elapsed = int(time.time() - start)

        # 30초마다 안내 로그
        if elapsed - last_notice >= 30:
            print(f"캡챠 인증 대기 중... {elapsed}초 경과")
            last_notice = elapsed

        if elapsed > timeout:
            raise Exception("캡챠/보안 인증 대기 시간 초과")

        time.sleep(1)


def wait_for_captcha_after_click(driver, context="", appear_window=12, timeout=CAPTCHA_WAIT_SECONDS):
    """
    버튼 클릭 직후 캡챠가 몇 초 뒤 뜨는 경우까지 감지한다.
    캡챠가 감지되어 해결까지 기다렸으면 True, 안 떴으면 False.
    """
    start = time.time()

    while time.time() - start < appear_window:
        if is_captcha_or_security_check_visible(driver):
            return wait_until_captcha_solved(driver, context=context, timeout=timeout)

        time.sleep(0.5)

    return False



# =========================================================
# 발행 클릭 후 캡챠/성공 상태 엄격 확인
# =========================================================

PUBLISH_CLICK_CAPTCHA_WATCH_SECONDS = 30   # 발행 레이어/버튼이 계속 남아 있을 때만 최대 30초 감시
PUBLISH_SAVING_WAIT_SECONDS = 180          # 버튼이 저장중/disabled면 티스토리 서버 처리를 더 기다림
PUBLISH_SUCCESS_STABLE_SECONDS = 2          # 레이어가 닫히고 캡챠가 없으면 2초만 확인 후 다음 단계
PUBLISH_STATE_POLL_SECONDS = 0.5            # 발행 상태 확인 간격


def _publish_after_click_state(driver):
    """
    발행 버튼 클릭 후 현재 상태를 점검한다.
    - publishModal: 발행 레이어가 아직 열려 있는지
    - publishBtn: 예약 발행/발행 버튼이 아직 보이는지
    - captcha: 캡챠/보안 인증 감지 여부
    - suspiciousSecurity: 캡챠 텍스트가 없어도 보안/인증류 UI가 의심되는지
    """
    try:
        driver.switch_to.default_content()
    except Exception:
        pass

    captcha = False
    bad_request = False
    try:
        bad_request = bool(is_bad_request_screen_visible(driver))
    except Exception:
        bad_request = False

    try:
        captcha = False if bad_request else bool(is_captcha_or_security_check_visible(driver))
    except Exception:
        captcha = False

    try:
        info = driver.execute_script(r"""
            function visible(el) {
                const r = el.getBoundingClientRect();
                const st = window.getComputedStyle(el);
                return r.width > 0 && r.height > 0 &&
                       st.display !== 'none' && st.visibility !== 'hidden' && st.opacity !== '0';
            }

            const bodyText = (document.body && document.body.innerText || '').trim();
            const lower = bodyText.toLowerCase();
            const badRequest = lower.includes('bad request') || lower.includes('400 bad request') || lower.includes('http error 400');
            const securityWords = [
                'captcha','recaptcha','hcaptcha','challenge','security','verify',
                '보안','인증','로봇','사람인지','자동 등록','자동등록','비정상적인 접근',
                '보안문자','인증을 완료','확인해 주세요','확인해주세요'
            ];

            const publishModal = Array.from(document.querySelectorAll(
                '.ReactModal__Content, .ReactModal__Overlay, [role="dialog"], .layer_post, .wrap_layer, .modal'
            )).some(el => {
                if (!visible(el)) return false;
                const t = (el.innerText || el.textContent || '').trim();
                return t.includes('발행') || t.includes('예약') || t.includes('공개') || t.includes('비공개') || t.includes('홈주제');
            });

            const publishCandidates = Array.from(document.querySelectorAll('button, a, div[role="button"], span[role="button"]'))
                .filter(el => {
                    if (!visible(el)) return false;
                    const t = (el.innerText || el.textContent || '').trim();
                    const id = (el.id || '').toLowerCase();
                    return id.includes('publish') || t === '발행' || t.includes('예약 발행') || t.includes('저장중');
                })
                .map(el => {
                    const t = (el.innerText || el.textContent || '').trim();
                    return {
                        text: t,
                        id: el.id || '',
                        disabled: !!el.disabled || el.getAttribute('disabled') !== null || el.getAttribute('aria-disabled') === 'true'
                    };
                });
            const publishBtn = publishCandidates.length > 0;
            const publishBtnDisabled = publishCandidates.some(x => x.disabled);
            const publishBtnText = publishCandidates.map(x => x.text || x.id).filter(Boolean).join(' / ').slice(0, 160);
            const saving = publishCandidates.some(x => (x.text || '').includes('저장중') || x.disabled);

            const suspiciousText = securityWords.some(w => lower.includes(w.toLowerCase()));

            const suspiciousIframe = Array.from(document.querySelectorAll('iframe')).some(fr => {
                const r = fr.getBoundingClientRect();
                const src = (fr.getAttribute('src') || '').toLowerCase();
                const title = (fr.getAttribute('title') || '').toLowerCase();
                const name = (fr.getAttribute('name') || '').toLowerCase();
                const id = (fr.id || '').toLowerCase();
                const joined = src + ' ' + title + ' ' + name + ' ' + id;
                if (joined.includes('bad request')) return false;
                if (['captcha','recaptcha','hcaptcha','challenge','security','verify'].some(k => joined.includes(k))) return true;
                // 발행 직후 화면 중앙/상단에 떠 있는 큰 iframe은 캡챠/인증창일 가능성이 있어 성공 처리하지 않음
                if (r.width >= 250 && r.height >= 120 && r.x >= 0 && r.y >= 0 && r.y < 700) {
                    if (!joined.includes('tistory') && !joined.includes('daumcdn') && !joined.includes('kakao')) return true;
                    if (joined.includes('captcha') || joined.includes('auth') || joined.includes('login')) return true;
                }
                return false;
            });

            return {
                url: location.href,
                publishModal,
                publishBtn,
                publishBtnDisabled,
                publishBtnText,
                saving,
                suspiciousText,
                suspiciousIframe,
                badRequest,
                suspiciousSecurity: !badRequest && (suspiciousText || suspiciousIframe),
                bodyText: bodyText.slice(0, 700)
            };
        """) or {}
    except Exception as e:
        info = {"error": str(e)[:200]}

    info["captcha"] = captcha
    info["badRequest"] = bool(info.get("badRequest") or bad_request)
    if info["badRequest"]:
        info["captcha"] = False
        info["suspiciousSecurity"] = False
    return info


def _click_final_publish_button_again(driver):
    """캡챠 인증 후 발행 레이어가 남아 있을 때 최종 발행 버튼을 다시 누른다."""
    clicked = safe_click(driver, [
        '//*[@id="publish-btn"]',
        '//button[contains(.,"예약 발행")]',
        '//button[contains(.,"발행")]',
        '//*[self::button or self::a or @role="button"][contains(.,"예약 발행")]',
        '//*[self::button or self::a or @role="button"][contains(.,"발행")]'
    ], timeout=1.2)

    if not clicked:
        clicked = click_by_text_js(driver, ["예약 발행", "발행"])

    return bool(clicked)


def wait_for_publish_result_or_captcha(driver, context="예약 발행", timeout=CAPTCHA_WAIT_SECONDS):
    """
    발행 버튼 클릭 후 다음 단계로 넘어가기 전 상태를 확인한다.

    성공으로 인정하는 조건:
    - 캡챠/보안 인증이 보이지 않고
    - 발행 레이어와 발행 버튼이 사라진 상태가 PUBLISH_SUCCESS_STABLE_SECONDS 동안 유지됨

    v13 fast:
    - 정상 발행인데 오래 기다리지 않도록 안정 확인 시간을 2초로 줄였다.
    - 캡챠/보안 인증이 실제로 보일 때만 긴 대기로 들어간다.

    캡챠/보안 인증이 감지되면 사용자가 직접 인증할 때까지 대기하고,
    인증 후 발행 버튼이 다시 보이면 한 번 더 클릭한다.
    """
    start = time.time()
    stable_start = None
    last_notice = 0
    handled_captcha = False

    print(f"발행 클릭 후 상태 확인 시작 ({context}) - 캡챠가 뜨면 인증 완료까지 대기합니다.")

    while True:
        elapsed = time.time() - start
        state = _publish_after_click_state(driver)

        if state.get("badRequest"):
            debug_path = dump_publish_debug(driver, reason="bad_request")
            raise Exception(f"발행 보안/인증 창 Bad Request 감지 - 재클릭 중단 / 디버그 저장: {debug_path}")

        if state.get("captcha") or state.get("suspiciousSecurity"):
            stable_start = None
            handled_captcha = True
            print(f"캡챠/보안 인증 가능 화면 감지 ({context}) - 직접 인증 완료까지 대기")
            wait_until_captcha_solved(driver, context=context, timeout=timeout)
            time.sleep(1.5)

            # 인증 후 레이어가 남아 있으면 다시 발행 버튼 클릭
            state_after = _publish_after_click_state(driver)
            if state_after.get("publishModal") or state_after.get("publishBtn"):
                print("캡챠 인증 후 발행 레이어/버튼 남아 있음 - 발행 버튼 재클릭")
                if _click_final_publish_button_again(driver):
                    start = time.time()
                    stable_start = None
                    time.sleep(1.0)
                    continue
            stable_start = None
            continue

        modal = bool(state.get("publishModal"))
        btn = bool(state.get("publishBtn"))
        saving = bool(state.get("saving"))

        # 발행 레이어/버튼이 사라졌을 때만 성공 후보. 단, 최소 안정 시간을 둔다.
        if not modal and not btn:
            if stable_start is None:
                stable_start = time.time()
                print(f"발행 레이어 닫힘 감지 - 캡챠 표시 여부 {PUBLISH_SUCCESS_STABLE_SECONDS}초만 확인")
            stable_elapsed = time.time() - stable_start
            if stable_elapsed >= PUBLISH_SUCCESS_STABLE_SECONDS:
                print("발행 완료 상태 안정 확인 - 다음 단계 진행")
                return True
        else:
            stable_start = None

            # 저장중/disabled면 서버 처리 중일 수 있으므로 더 기다린다.
            wait_limit = PUBLISH_SAVING_WAIT_SECONDS if saving else PUBLISH_CLICK_CAPTCHA_WATCH_SECONDS
            if elapsed > wait_limit:
                debug_path = dump_reserve_debug(driver)
                raise Exception(
                    f"발행 후 {wait_limit}초 동안 완료/캡챠 해결 상태가 확인되지 않음 "
                    f"- 다음 단계로 넘어가지 않도록 중단 / 디버그 저장: {debug_path}"
                )

        if elapsed - last_notice >= 5:
            last_notice = elapsed
            print(
                "발행 후 대기 중... "
                f"{int(elapsed)}초 / modal={modal}, btn={btn}, saving={saving}, "
                f"btnText={state.get('publishBtnText')}, captcha={state.get('captcha')}, security={state.get('suspiciousSecurity')}"
            )

        if elapsed > timeout:
            debug_path = dump_reserve_debug(driver)
            raise Exception(f"발행 후 캡챠/완료 대기 시간 초과 / 디버그 저장: {debug_path}")

        time.sleep(PUBLISH_STATE_POLL_SECONDS)

def reserve_publish(driver, reserve_datetime, thumb_path=None, home_topic=None):
    driver.switch_to.default_content()

    if not open_publish_layer(driver):
        raise Exception("완료 버튼/발행 레이어 못찾음")

    time.sleep(0.3)

    # 홈주제 건강 선택을 대표이미지 업로드보다 먼저 실행
    # 대표이미지 업로드 직후에는 화면이 처리 중이라 홈주제 클릭이 씹히는 경우가 있음
    select_home_topic_health(driver, home_topic)
    time.sleep(0.05)

    # 발행 레이어가 열린 뒤 대표이미지 업로드 시도
    if thumb_path:
        upload_thumbnail(driver, thumb_path)
        time.sleep(0.05)

    if not click_reserve_option(driver):
        debug_path = dump_reserve_debug(driver)
        raise Exception(f"예약 옵션 클릭 실패 - 현재 발행 방지를 위해 중단 / 디버그 저장: {debug_path}")

    time.sleep(0.05)

    if isinstance(reserve_datetime, datetime):
        dt = reserve_datetime
    else:
        dt = parse_reserve_datetime_value(reserve_datetime)

    # 1) 날짜 선택
    date_ok = click_calendar_and_select_date(driver, dt)

    if not date_ok:
        debug_path = dump_reserve_debug(driver)
        raise Exception(f"예약 날짜 선택 실패 - 현재 발행 방지를 위해 중단 / 디버그 저장: {debug_path}")

    # 2) 시간/분 입력: 티스토리는 dateHour/dateMinute input 사용
    time_ok, actual_hour, actual_minute = set_reserve_hour_minute(driver, dt)

    if not time_ok:
        # 실제 입력값이 13:00처럼 맞게 들어간 경우는 정상으로 인정
        if reserve_time_values_match(dt, actual_hour, actual_minute):
            print("예약 시간 입력 검증 보정 통과:", f"{actual_hour}:{actual_minute}")
            time_ok = True
        else:
            debug_path = dump_reserve_debug(driver)
            raise Exception(
                f"예약 시간 입력 실패 - 현재 발행 방지를 위해 중단 "
                f"/ 입력값: {actual_hour}:{actual_minute} / 디버그 저장: {debug_path}"
            )

    print("예약 설정 완료:", dt.strftime("%Y-%m-%d %H:%M"))

    # 티스토리 UI가 시간값을 다시 바꾸는 경우가 있어 발행 직전 최종 확인/보정
    if not final_verify_and_fix_reserve_time(driver, dt):
        debug_path = dump_reserve_debug(driver)
        raise Exception(
            f"예약 시간 최종 확인 실패 - 현재 발행 방지를 위해 중단 "
            f"/ 디버그 저장: {debug_path}"
        )

    time.sleep(0.05)

    # 발행 버튼 클릭 직전 캡챠/보안 인증이 이미 떠 있으면 먼저 대기
    wait_until_captcha_solved(driver, context="발행 전")

    final_clicked = safe_click(driver, [
        '//*[@id="publish-btn"]',
        '//button[contains(.,"예약 발행")]',
        '//button[contains(.,"발행")]',
        '//*[self::button or self::a or @role="button"][contains(.,"예약 발행")]',
        '//*[self::button or self::a or @role="button"][contains(.,"발행")]'
    ], timeout=1.2)

    if not final_clicked:
        final_clicked = click_by_text_js(driver, ["예약 발행", "발행"])

    if not final_clicked:
        raise Exception("최종 예약 발행 버튼 못찾음")

    # 발행 버튼 클릭 후 캡챠/보안 인증/완료 상태를 엄격하게 확인한다.
    # 캡챠가 늦게 뜨거나 인증창 감지가 애매한 경우에도 바로 다음 행으로 넘어가지 않게 막는다.
    wait_for_publish_result_or_captcha(driver, context="예약 발행")

    print("예약 발행 완료")


# =========================================================
# 파일명 보정
# =========================================================

def _absolute_blog_url(blog_name, href):
    href = str(href or "").strip()
    if not href:
        return ""
    if href.startswith("http://") or href.startswith("https://"):
        return href
    if href.startswith("//"):
        return "https:" + href
    if not href.startswith("/"):
        href = "/" + href
    return f"https://{blog_name}.tistory.com{href}"


def _extract_post_id_from_public_page(driver):
    try:
        html = driver.execute_script("return document.documentElement.innerHTML || '';") or ""
    except Exception:
        html = ""

    patterns = [
        r"entryId['\"]?\s*[:=]\s*['\"]?(\d+)",
        r"articleId['\"]?\s*[:=]\s*['\"]?(\d+)",
        r"postId['\"]?\s*[:=]\s*['\"]?(\d+)",
        r"/manage/newpost/(\d+)",
        r"/m/(\d+)",
    ]
    for pattern in patterns:
        m = re.search(pattern, html, flags=re.IGNORECASE)
        if m:
            return m.group(1)
    return ""


def find_existing_post_edit_url(driver, blog_name, title):
    title = re.sub(r"\s+", " ", str(title or "")).strip()
    if not title:
        raise Exception("rep 수정 대상 제목이 비어 있습니다")

    manage_url = (
        f"https://{blog_name}.tistory.com/manage/posts"
        f"?searchKeyword={quote(title)}&searchType=title&visibility=all"
    )
    safe_get(driver, manage_url)
    wait_login(driver)
    wait_page_ready(driver)

    # Search results often arrive after DOMContentLoaded. Poll for links
    # instead of applying a fixed one-second delay to every rep edit.
    search_deadline = time.time() + 1.5
    while time.time() < search_deadline:
        try:
            if driver.execute_script(
                "return document.querySelectorAll('a[href]').length > 5;"
            ):
                break
        except Exception:
            pass
        time.sleep(0.05)

    result = driver.execute_script(
        r"""
        const title = arguments[0];
        const norm = s => String(s || '').replace(/\s+/g, ' ').trim();
        const needle = norm(title);
        const links = Array.from(document.querySelectorAll('a[href]'));

        function sameTitle(text) {
            text = norm(text);
            if (!text || !needle) return false;
            return text === needle || text.includes(needle) || needle.includes(text);
        }

        for (const a of links) {
            const text = norm(a.innerText || a.textContent || '');
            if (!sameTitle(text)) continue;

            let node = a;
            for (let depth = 0; node && depth < 9; depth++, node = node.parentElement) {
                const edit = Array.from(node.querySelectorAll('a[href]')).find(el => {
                    const href = el.getAttribute('href') || '';
                    const label = norm(el.innerText || el.textContent || el.getAttribute('aria-label') || '');
                    return href.includes('/manage/newpost/') || label.includes('수정');
                });
                if (edit) return {editHref: edit.getAttribute('href') || '', publicHref: a.getAttribute('href') || '', text};
            }
            return {editHref: '', publicHref: a.getAttribute('href') || '', text};
        }

        const editLinks = links.filter(a => (a.getAttribute('href') || '').includes('/manage/newpost/'));
        if (editLinks.length === 1) {
            return {editHref: editLinks[0].getAttribute('href') || '', publicHref: '', text: ''};
        }
        return null;
        """,
        title
    )

    if not result:
        raise Exception(f"rep 수정 대상 글을 관리 목록에서 찾지 못했습니다: {title}")

    edit_href = (result.get("editHref") or "").strip()
    if edit_href:
        edit_url = _absolute_blog_url(blog_name, edit_href)
        print("rep 수정 URL 찾음:", edit_url)
        return edit_url

    public_href = (result.get("publicHref") or "").strip()
    if public_href:
        public_url = _absolute_blog_url(blog_name, public_href)
        safe_get(driver, public_url)
        wait_page_ready(driver)
        time.sleep(1)

        edit_href = driver.execute_script(
            r"""
            const edit = Array.from(document.querySelectorAll('a[href]')).find(a => {
                const href = a.getAttribute('href') || '';
                const label = String(a.innerText || a.textContent || a.getAttribute('aria-label') || '');
                return href.includes('/manage/newpost/') || label.includes('수정');
            });
            return edit ? edit.getAttribute('href') : '';
            """
        )
        if edit_href:
            edit_url = _absolute_blog_url(blog_name, edit_href)
            print("rep 공개글에서 수정 URL 찾음:", edit_url)
            return edit_url

        post_id = _extract_post_id_from_public_page(driver)
        if post_id:
            edit_url = f"https://{blog_name}.tistory.com/manage/newpost/{post_id}?type=post&returnURL=%2Fmanage%2Fposts%2F"
            print("rep 공개글 ID로 수정 URL 생성:", edit_url)
            return edit_url

    raise Exception(f"rep 수정 URL을 만들지 못했습니다: {title}")


def get_publish_layer_date_text(driver):
    driver.switch_to.default_content()
    try:
        return driver.execute_script(r"""
            const modals = Array.from(document.querySelectorAll(
                '.ReactModal__Content.editor_layer, .ReactModal__Content'
            )).filter(m => {
                const r = m.getBoundingClientRect();
                const text = (m.innerText || m.textContent || '').trim();
                return r.width > 0 && r.height > 0 && text.includes('발행일');
            });
            const modal = modals[0] || document;

            function norm(s) {
                return String(s || '').replace(/\s+/g, ' ').trim();
            }

            const terms = Array.from(modal.querySelectorAll('dt, th, strong, span, div, label'));
            for (const term of terms) {
                if (norm(term.innerText || term.textContent) !== '발행일') continue;
                let node = term.nextElementSibling;
                for (let i = 0; node && i < 3; i++, node = node.nextElementSibling) {
                    const text = norm(node.innerText || node.textContent);
                    const m = text.match(/\d{4}[-./]\d{1,2}[-./]\d{1,2}\s+\d{1,2}\s*:\s*\d{2}/);
                    if (m) return m[0].replace(/\s*:\s*/, ':');
                }
            }

            const text = norm(modal.innerText || modal.textContent);
            const m = text.match(/\d{4}[-./]\d{1,2}[-./]\d{1,2}\s+\d{1,2}\s*:\s*\d{2}/);
            return m ? m[0].replace(/\s*:\s*/, ':') : '';
        """) or ""
    except Exception:
        return ""


def format_expected_publish_date_text(value):
    if value is None or str(value).strip() == "":
        return ""
    try:
        dt = normalize_reserve_datetime(value)
        if not dt:
            dt = parse_reserve_datetime_value(value)
        return dt.strftime("%Y-%m-%d %H:%M")
    except Exception:
        return re.sub(r"\s+", " ", str(value)).strip()


def normalize_publish_date_text(value):
    text = re.sub(r"\s+", " ", str(value or "")).strip()
    m = re.search(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})\s+(\d{1,2})\s*:\s*(\d{2})", text)
    if not m:
        return text
    y, mo, d, h, mi = [int(x) for x in m.groups()]
    return f"{y:04d}-{mo:02d}-{d:02d} {h:02d}:{mi:02d}"


def update_publish_without_reserve(driver, thumb_path=None, home_topic=None, expected_publish_datetime=None):
    driver.switch_to.default_content()

    if not open_publish_layer(driver):
        raise Exception("rep 수정 저장 레이어를 열지 못했습니다")

    time.sleep(0.3)
    original_publish_date = get_publish_layer_date_text(driver)
    expected_publish_date = format_expected_publish_date_text(expected_publish_datetime)
    if original_publish_date:
        print("rep 기존 발행일 유지 확인:", original_publish_date)
    if expected_publish_date:
        print("rep 엑셀 C열 발행일 기준:", expected_publish_date)

    original_norm = normalize_publish_date_text(original_publish_date)
    expected_norm = normalize_publish_date_text(expected_publish_date)
    if expected_norm and original_norm and original_norm != expected_norm:
        raise Exception(
            f"rep 수정 화면 발행일이 엑셀 C열과 다릅니다 - 저장 중단 / C열 {expected_norm} / 화면 {original_norm}"
        )

    select_home_topic_health(driver, home_topic)
    time.sleep(0.05)

    if thumb_path:
        upload_thumbnail(driver, thumb_path)
        time.sleep(0.05)

    current_publish_date = get_publish_layer_date_text(driver)
    current_norm = normalize_publish_date_text(current_publish_date)
    if original_norm and current_norm and current_norm != original_norm:
        raise Exception(
            f"rep 수정 중 발행일 변경 감지 - 저장 중단 / 기존 {original_norm} / 현재 {current_norm}"
        )
    if expected_norm and current_norm and current_norm != expected_norm:
        raise Exception(
            f"rep 수정 중 발행일이 엑셀 C열과 달라졌습니다 - 저장 중단 / C열 {expected_norm} / 현재 {current_norm}"
        )

    wait_until_captcha_solved(driver, context="rep 수정 저장")

    final_clicked = safe_click(driver, [
        '//*[@id="publish-btn"]',
        '//button[contains(.,"공개 발행")]',
        '//button[contains(.,"발행")]',
        '//button[contains(.,"저장")]',
        '//*[self::button or self::a or @role="button"][contains(.,"공개 발행")]',
        '//*[self::button or self::a or @role="button"][contains(.,"발행")]',
        '//*[self::button or self::a or @role="button"][contains(.,"저장")]'
    ], timeout=1.2)

    if not final_clicked:
        final_clicked = click_by_text_js(driver, ["공개 발행", "발행", "저장"])

    if not final_clicked:
        raise Exception("rep 수정 최종 저장/발행 버튼을 찾지 못했습니다")

    wait_for_publish_result_or_captcha(driver, context="rep 수정 저장")
    print("rep 수정 저장 완료")


def normalize_html_filename(value):
    name = str(value).strip()

    if name.lower().endswith(".html"):
        return name

    return name + ".html"



def merge_keyword_and_tags(keyword_value, tags_text):
    """
    엑셀 B열 키워드 + HTML 하단 복사용 태그를 합쳐서 태그 입력용 문자열 생성.
    중복 제거, 빈 값 제거.
    """
    items = []

    def add_from_text(text):
        if text is None:
            return

        text = str(text).strip()

        if not text:
            return

        parts = re.split(r"[,;\n\r]+", text)

        for p in parts:
            p = p.strip().lstrip("#").strip()
            if p:
                items.append(p)

    add_from_text(keyword_value)
    add_from_text(tags_text)

    result = []
    seen = set()

    for item in items:
        key = item.replace(" ", "").lower()

        if key in seen:
            continue

        seen.add(key)
        result.append(item)

    result = result[:15]

    return ", ".join(result)



def parse_time_cell(value):
    """
    엑셀 E1:I1 발행시간 값을 datetime.time 형태로 변환.
    지원:
    - 09:30
    - 9:30
    - 09:30:00
    - 엑셀 시간값
    - datetime/time 객체
    """
    if value is None:
        return None

    # datetime 객체
    if isinstance(value, datetime):
        return value.time().replace(second=0, microsecond=0)

    # datetime.time 객체처럼 hour/minute가 있는 경우
    if hasattr(value, "hour") and hasattr(value, "minute"):
        return value.replace(second=0, microsecond=0)

    # 엑셀 시간 숫자값: 0.5 = 12:00
    if isinstance(value, (int, float)):
        total_minutes = int(round(float(value) * 24 * 60)) % (24 * 60)
        h = total_minutes // 60
        m = total_minutes % 60
        return datetime.strptime(f"{h:02d}:{m:02d}", "%H:%M").time()

    text = str(value).strip()

    if not text:
        return None

    text = text.replace("시", ":").replace("분", "")
    text = text.replace(".", ":")
    text = re.sub(r"\s+", "", text)

    # 오전/오후 처리
    is_pm = "오후" in text or "PM" in text.upper()
    is_am = "오전" in text or "AM" in text.upper()

    text = text.replace("오전", "").replace("오후", "")
    text = text.replace("AM", "").replace("PM", "").replace("am", "").replace("pm", "")

    # 날짜까지 들어온 경우 시간 부분만 추출
    m = re.search(r"(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?", text)
    if not m:
        return None

    hour = int(m.group(1))
    minute = int(m.group(2))

    if is_pm and hour < 12:
        hour += 12

    if is_am and hour == 12:
        hour = 0

    if hour < 0 or hour > 23 or minute < 0 or minute > 59:
        return None

    return datetime.strptime(f"{hour:02d}:{minute:02d}", "%H:%M").time()


def get_sheet_publish_schedule(ws):
    """
    D1: 하루 발행횟수
    E1: 첫 번째 발행시간
    F1: 두 번째 발행시간
    G1: 세 번째 발행시간
    H1: 네 번째 발행시간
    I1: 다섯 번째 발행시간
    """
    raw_count = ws["D1"].value

    times = []
    for col in range(5, 10):  # E:I
        t = parse_time_cell(ws.cell(row=1, column=col).value)
        if t is not None:
            times.append(t)

    try:
        daily_count = int(raw_count) if raw_count is not None and str(raw_count).strip() != "" else len(times)
    except Exception:
        daily_count = len(times)

    if daily_count <= 0:
        daily_count = len(times)

    if daily_count > len(times):
        daily_count = len(times)

    times = times[:daily_count]

    return daily_count, times


def build_auto_reserve_datetimes(need_count, schedule_times):
    """
    C열 예약시간이 비어 있는 행에 자동으로 넣을 예약일시 목록 생성.
    오늘부터 시작하되, 현재 시각보다 5분 이상 미래인 시간만 사용.
    """
    if need_count <= 0:
        return []

    if not schedule_times:
        return []

    result = []
    now = datetime.now()
    min_dt = now + timedelta(minutes=5)

    day_offset = 0

    while len(result) < need_count and day_offset < 365:
        base_date = now.date() + timedelta(days=day_offset)

        for t in schedule_times:
            dt = datetime.combine(base_date, t)

            if dt <= min_dt:
                continue

            result.append(dt)

            if len(result) >= need_count:
                break

        day_offset += 1

    return result


def resolve_reserve_time_for_row(ws, row, auto_datetimes, auto_index):
    """
    C열 예약시간이 있으면 그대로 사용.
    C열이 비어 있으면 D1/E1:I1 설정에 따라 자동 예약시간 생성 후 C열에 기록.
    """
    cell = ws.cell(row=row, column=3)
    reserve_time = cell.value

    if reserve_time:
        return reserve_time, auto_index

    if auto_index >= len(auto_datetimes):
        raise Exception("예약시간이 비어 있고 D1/E1:I1 자동 발행시간 설정도 부족합니다.")

    reserve_time = auto_datetimes[auto_index]
    auto_index += 1

    cell.value = reserve_time
    cell.number_format = "yyyy-mm-dd hh:mm"

    print("자동 예약시간 입력:", reserve_time.strftime("%Y-%m-%d %H:%M"))

    return reserve_time, auto_index



def prefill_blank_reserve_times(ws, wb):
    """
    C열 예약시간이 비어 있으면 D1~I1 설정을 기준으로 먼저 채워 넣고 저장.
    D1 = 하루 발행횟수
    E1:I1 = 1~5번째 발행시간
    """
    daily_count, schedule_times = get_sheet_publish_schedule(ws)

    rows_to_process = [
        r for r in range(3, ws.max_row + 1)
        if ws.cell(row=r, column=1).value
    ]

    blank_rows = [
        r for r in rows_to_process
        if not ws.cell(row=r, column=3).value
    ]

    if not blank_rows:
        return daily_count, schedule_times

    if not schedule_times:
        raise Exception("C열 예약시간이 비어 있는데 E1:I1 발행시간 설정이 없습니다.")

    auto_datetimes = build_auto_reserve_datetimes(
        len(blank_rows),
        schedule_times
    )

    if len(auto_datetimes) < len(blank_rows):
        raise Exception("자동 예약시간 생성에 실패했습니다.")

    for row, dt in zip(blank_rows, auto_datetimes):
        cell = ws.cell(row=row, column=3)
        cell.value = dt
        cell.number_format = "yyyy-mm-dd hh:mm"
        print(f"[{ws.title}] C{row} 예약시간 자동 입력:", dt.strftime("%Y-%m-%d %H:%M"))

    save_workbook_safe(wb)

    return daily_count, schedule_times



def format_fail_reason(err):
    """
    엑셀 F열 실패이유에 쓸 텍스트.
    너무 길면 엑셀 가독성을 위해 300자까지만 저장.
    """
    text = str(err).replace("\n", " ").replace("\r", " ").strip()

    if len(text) > 300:
        text = text[:300] + "..."

    return text



def ensure_driver_alive(driver):
    """
    크롬 창이 닫히거나 세션이 끊겼는지 확인.
    """
    try:
        _ = driver.current_url
        return True
    except Exception:
        return False



def numeric_filename_key(value):
    """
    B1 데이터 폴더 파일명이 숫자일 때 숫자 기준 정렬.
    예: 3, 3.html, 10.html → 3, 10
    """
    if value is None:
        return 999999999

    text = str(value).strip()

    m = re.search(r"(\d+)", text)

    if m:
        return int(m.group(1))

    return 999999999


def normalize_reserve_datetime(value):
    """
    엑셀 C열 예약시간 값을 datetime으로 변환.
    실패하면 None.
    """
    try:
        return parse_reserve_datetime_value(value)
    except Exception:
        return None

def build_schedule_after_last_ok(ws, blank_rows, schedule_times):
    """
    E열 비고가 ok인 행들의 C열 예약시간 중 가장 늦은 날짜를 찾고,
    그 다음 날짜부터 D1/E1:I1 시간표대로 blank_rows에 배정할 예약시간 생성.

    원칙:
    - ok가 하나라도 있고 C열 예약시간이 있으면: 마지막 ok 날짜 + 1일부터 시작
    - ok 예약시간이 없으면: 오늘부터 시작하되 현재시각+5분 이후만 사용
    - blank_rows는 숫자 파일명 오름차순으로 이미 정렬해서 들어온다고 가정
    """
    if not blank_rows:
        return []

    if not schedule_times:
        raise Exception("C열 예약시간이 비어 있는데 E1:I1 발행시간 설정이 없습니다.")

    ok_datetimes = []

    for row in range(3, ws.max_row + 1):
        status = ws.cell(row=row, column=5).value

        if status is None:
            continue

        if str(status).strip().lower() != "ok":
            continue

        dt = normalize_reserve_datetime(ws.cell(row=row, column=3).value)

        if dt:
            ok_datetimes.append(dt)

    now = datetime.now()
    min_dt = now + timedelta(minutes=5)

    if ok_datetimes:
        latest_ok_dt = max(ok_datetimes)
        start_date = latest_ok_dt.date() + timedelta(days=1)
        print(f"[{ws.title}] 마지막 ok 예약일:", latest_ok_dt.strftime("%Y-%m-%d %H:%M"))
        print(f"[{ws.title}] 새 예약 시작일:", start_date.strftime("%Y-%m-%d"))
    else:
        start_date = now.date()
        print(f"[{ws.title}] ok 예약시간 없음 - 오늘부터 자동 배정")

    result = []
    day_offset = 0

    while len(result) < len(blank_rows) and day_offset < 365:
        base_date = start_date + timedelta(days=day_offset)

        for t in schedule_times:
            dt = datetime.combine(base_date, t).replace(second=0, microsecond=0)

            # ok 기준 다음날이면 과거 시간이어도 보통 미래지만,
            # ok가 없는 경우 오늘이면 현재시각보다 미래만 사용
            if not ok_datetimes and dt <= min_dt:
                continue

            result.append(dt)

            if len(result) >= len(blank_rows):
                break

        day_offset += 1

    if len(result) < len(blank_rows):
        raise Exception("자동 예약시간 생성에 실패했습니다.")

    return result


def prefill_blank_reserve_times_after_ok(ws, wb):
    """
    C열 예약시간이 비어 있는 행 중 E열 비고가 ok가 아닌 행만 대상으로,
    ok 행들의 마지막 예약일 다음 날짜부터 예약시간을 자동으로 채운다.

    파일명은 숫자 기준 오름차순으로 배정:
    3.html → 4.html → 5.html 순서
    """
    daily_count, schedule_times = get_sheet_publish_schedule(ws)

    rows_to_fill = []

    for row in range(3, ws.max_row + 1):
        file_value = ws.cell(row=row, column=1).value

        if not file_value:
            continue

        status = ws.cell(row=row, column=5).value
        reserve_value = ws.cell(row=row, column=3).value

        # 이미 ok면 건너뜀
        if status is not None and str(status).strip().lower() == "ok":
            continue

        # 예약시간이 이미 있으면 건너뜀
        if reserve_value is not None and str(reserve_value).strip():
            continue

        rows_to_fill.append(row)

    if not rows_to_fill:
        return daily_count, schedule_times

    # 숫자 파일명 기준 정렬
    rows_to_fill.sort(
        key=lambda r: numeric_filename_key(ws.cell(row=r, column=1).value)
    )

    auto_datetimes = build_schedule_after_last_ok(
        ws,
        rows_to_fill,
        schedule_times
    )

    for row, dt in zip(rows_to_fill, auto_datetimes):
        cell = ws.cell(row=row, column=3)
        cell.value = dt
        cell.number_format = "yyyy-mm-dd hh:mm"

        print(
            f"[{ws.title}] C{row} 예약시간 자동 입력:",
            ws.cell(row=row, column=1).value,
            "→",
            dt.strftime("%Y-%m-%d %H:%M")
        )

    save_workbook_safe(wb)

    return daily_count, schedule_times



def excel_file_key(value):
    """
    엑셀 A열 파일명과 B1 데이터 폴더 파일명을 비교하기 위한 key.
    3, 3.html, 003.html 같은 숫자 파일명을 최대한 같은 기준으로 비교.
    """
    if value is None:
        return ""

    text = str(value).strip()

    if not text:
        return ""

    base = os.path.basename(text)

    if base.lower().endswith(".html"):
        stem = os.path.splitext(base)[0]
    else:
        stem = base

    if stem.isdigit():
        return str(int(stem))

    return stem.lower()


def display_filename_for_excel(filename):
    """
    엑셀 A열에 넣을 파일명.
    숫자.html이면 숫자만 넣고, 그 외 파일은 확장자 포함.
    """
    base = os.path.basename(str(filename).strip())

    stem, ext = os.path.splitext(base)

    if ext.lower() == ".html" and stem.isdigit():
        return int(stem)

    return base


def sync_data_html_files_to_excel(ws, wb, html_folder):
    """
    B1 데이터 폴더에 있는 HTML 파일 중 엑셀 A열에 없는 새 파일을
    엑셀 맨 아래에 추가한다.

    추가만 하고 예약시간은 비워둔다.
    이후 prefill_blank_reserve_times_after_ok()에서
    마지막 ok 다음 날짜 기준으로 C열 예약시간을 자동 계산한다.
    """
    if not os.path.isdir(html_folder):
        print(f"[{ws.title}] B1 데이터 폴더 없음:", html_folder)
        return []

    # 엑셀에 이미 있는 파일 key
    existing_keys = set()

    for row in range(3, ws.max_row + 1):
        value = ws.cell(row=row, column=1).value
        key = excel_file_key(value)

        if key:
            existing_keys.add(key)

    # B1 데이터 폴더의 html 파일 목록
    html_files = []

    for name in os.listdir(html_folder):
        if not str(name).lower().endswith(".html"):
            continue

        if should_ignore_data_html_file(name):
            print(f"[{ws.title}] 생성/디버그 HTML 제외:", name)
            continue

        path = os.path.join(html_folder, name)

        if not os.path.isfile(path):
            continue

        key = excel_file_key(name)

        if not key:
            continue

        if key in existing_keys:
            continue

        html_files.append(name)

    if not html_files:
        return []

    html_files.sort(key=numeric_filename_key)

    # 실제 데이터가 있는 마지막 행 찾기
    last_row = 2

    for row in range(3, ws.max_row + 1):
        if ws.cell(row=row, column=1).value:
            last_row = row

    added_rows = []

    for name in html_files:
        last_row += 1

        ws.cell(row=last_row, column=1).value = display_filename_for_excel(name)
        ws.cell(row=last_row, column=2).value = ""
        ws.cell(row=last_row, column=3).value = ""
        ws.cell(row=last_row, column=4).value = ""
        ws.cell(row=last_row, column=5).value = ""
        ws.cell(row=last_row, column=6).value = ""

        added_rows.append(last_row)

        print(f"[{ws.title}] 새 HTML 파일 엑셀 추가: {name} → A{last_row}")

    save_workbook_safe(wb)

    return added_rows



def parse_reserve_datetime_value(value):
    """
    예약시간 파싱 강화.
    지원 형식:
    - datetime 객체
    - 2026-05-26 09:30
    - 2026-05-26 09:30:00
    - 2026-05-26 09:30 AM
    - 2026-05-26 09:30:00 AM
    - 2026.05.26 09:30
    - 2026/05/26 09:30
    - 엑셀 표시 문자열에 남는 AM/PM
    """
    if value is None:
        raise Exception("예약시간이 비어 있습니다.")

    if isinstance(value, datetime):
        return value.replace(second=0, microsecond=0)

    text = str(value).strip()

    if not text:
        raise Exception("예약시간이 비어 있습니다.")

    # 한국식 오전/오후 → AM/PM
    text = text.replace("오전", "AM").replace("오후", "PM")

    # 공백 정리
    text = re.sub(r"\s+", " ", text).strip()

    # 2026-05-26 09:30:00 AM 같은 형식 포함
    formats = [
        "%Y-%m-%d %H:%M",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %I:%M %p",
        "%Y-%m-%d %I:%M:%S %p",

        "%Y.%m.%d %H:%M",
        "%Y.%m.%d %H:%M:%S",
        "%Y.%m.%d %I:%M %p",
        "%Y.%m.%d %I:%M:%S %p",

        "%Y/%m/%d %H:%M",
        "%Y/%m/%d %H:%M:%S",
        "%Y/%m/%d %I:%M %p",
        "%Y/%m/%d %I:%M:%S %p",
    ]

    for fmt in formats:
        try:
            return datetime.strptime(text, fmt).replace(second=0, microsecond=0)
        except Exception:
            pass

    # 날짜와 시간만 정규식으로 추출
    # 예: 2026-05-26 09:30:00 AM, 2026.05.26 9:30 PM
    m = re.search(
        r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM|am|pm)?",
        text
    )

    if m:
        y = int(m.group(1))
        mo = int(m.group(2))
        d = int(m.group(3))
        h = int(m.group(4))
        mi = int(m.group(5))
        ap = m.group(7)

        if ap:
            ap = ap.upper()

            if ap == "PM" and h < 12:
                h += 12

            if ap == "AM" and h == 12:
                h = 0

        return datetime(y, mo, d, h, mi)

    raise Exception(f"예약시간 형식을 해석할 수 없습니다: {text}")





# ─────────────────────────────────────────────────────────
# v18: B1을 실제 데이터 폴더로 사용 + 백업은 B1\backup
# ─────────────────────────────────────────────────────────
def get_b1_data_folder(ws):
    r"""
    엑셀 B1 자체를 실제 HTML 데이터 폴더로 사용한다.
    예: B1 = n:\개인\post\data\data-coin
        HTML 파일 = n:\개인\post\data\data-coin\*.html
        백업 = n:\개인\post\data\data-coin\backup
    """
    raw = ws["B1"].value
    if raw is None or str(raw).strip() == "":
        raise ValueError(f"[{ws.title}] B1에 실제 데이터 폴더 경로가 없습니다.")

    folder = str(raw).strip().strip('"').strip("'")
    p = Path(folder)

    if not p.exists():
        raise FileNotFoundError(f"[{ws.title}] B1 데이터 폴더를 찾을 수 없습니다: {p}")
    if not p.is_dir():
        raise NotADirectoryError(f"[{ws.title}] B1은 폴더 경로여야 합니다: {p}")

    return p


def backup_excel_for_target_sheets_v18(target_sheets):
    """
    기존 전역 BACKUP_DIR 대신 각 시트의 B1\backup에 엑셀 백업.
    같은 B1을 여러 시트가 쓰면 한 번만 백업한다.
    """
    if not os.path.exists(EXCEL_FILE):
        raise FileNotFoundError(f"엑셀 파일이 없습니다: {EXCEL_FILE}")

    seen = set()
    mmdd = datetime.now().strftime("%m%d")

    for ws in target_sheets:
        data_dir = get_b1_data_folder(ws)
        key = str(data_dir.resolve()).lower()
        if key in seen:
            continue
        seen.add(key)

        backup_dir = data_dir / "backup"
        backup_dir.mkdir(parents=True, exist_ok=True)

        backup_file = backup_dir / f"blog_{mmdd}.xlsx"
        if backup_file.exists():
            idx = 2
            while True:
                candidate = backup_dir / f"blog_{mmdd}_{idx}.xlsx"
                if not candidate.exists():
                    backup_file = candidate
                    break
                idx += 1

        shutil.copy2(EXCEL_FILE, backup_file)
        print("엑셀 백업 완료:", backup_file)


def prepare_sheet_before_chrome(wb, ws):
    """
    크롬을 열기 전에 엑셀/data 상태를 먼저 정리하고
    실제 업로드할 행이 있는지 확인한다.

    목적:
    - 모든 행이 E열 ok이면 크롬을 열 필요 없음
    - B1 데이터 폴더에 새 html 파일이 있으면 엑셀에 추가
    - C열 예약시간이 빈 새 파일은 마지막 ok 다음 날짜 기준으로 자동 입력
    """
    path2_name = str(ws["B1"].value).strip()
    blog_name = str(ws["C1"].value).strip()

    # B1 자체가 실제 데이터 폴더. 디버그/백업도 B1 아래에 생성.
    html_folder = str(get_b1_data_folder(ws))
    set_debug_dir_for_sheet("", html_folder)

    # 헤더 보정
    ws.cell(row=2, column=1).value = "파일이름"
    ws.cell(row=2, column=2).value = "키워드"
    ws.cell(row=2, column=3).value = "예약시간"
    ws.cell(row=2, column=4).value = "제목"
    ws.cell(row=2, column=5).value = "비고"
    ws.cell(row=2, column=6).value = "실패이유"
    ws.cell(row=2, column=7).value = "이미지종류"
    ws.cell(row=2, column=7).value = "이미지종류"

    # B1 데이터 폴더에 새 HTML 파일이 있으면 엑셀에 먼저 추가
    added_rows = sync_data_html_files_to_excel(ws, wb, html_folder)

    if added_rows:
        print(f"[{ws.title}] 새 HTML 파일 {len(added_rows)}개 엑셀 추가")


    # 예약시간 자동 입력
    try:
        daily_count, schedule_times = prefill_blank_reserve_times_after_ok(ws, wb)
        adjust_past_reserve_times(ws, wb)
    except Exception as e:
        print(f"[{ws.title}] 예약시간 자동 입력/보정 중 오류:", str(e))
        daily_count, schedule_times = get_sheet_publish_schedule(ws)

    rep_rows = [
        r for r in range(3, ws.max_row + 1)
        if ws.cell(row=r, column=1).value and _is_replace_status(ws.cell(row=r, column=5).value)
    ]

    if daily_count <= 0 and not rep_rows:
        return {
            "sheet": ws.title,
            "blog_name": blog_name,
            "html_folder": html_folder,
            "work_rows": [],
            "count": 0,
        }

    # 실제 업로드 대상 계산: A열 파일 있고 E열이 ok가 아닌 행
    work_rows = []

    for row in range(3, ws.max_row + 1):
        file_value = ws.cell(row=row, column=1).value

        if not file_value:
            continue

        status = ws.cell(row=row, column=5).value

        if status is not None and str(status).strip().lower() == "ok":
            continue
        if daily_count <= 0 and not _is_replace_status(status):
            continue
        if _is_retry_blocked_status(status, ws.cell(row=row, column=6).value):
            continue
        if _is_later_blocked_today(ws, row):
            continue

        work_rows.append(row)

    work_rows.sort(
        key=lambda r: numeric_filename_key(ws.cell(row=r, column=1).value)
    )

    return {
        "sheet": ws.title,
        "blog_name": blog_name,
        "html_folder": html_folder,
        "work_rows": work_rows,
        "count": len(work_rows),
    }



def next_schedule_datetime_after(threshold_dt, schedule_times, occupied=None):
    """
    threshold_dt 이후의 다음 발행시간표 슬롯을 반환.
    occupied에 이미 예약된 시간이 있으면 건너뜀.
    """
    if occupied is None:
        occupied = set()

    if not schedule_times:
        raise Exception("예약시간 자동 보정 실패: E1:I1 발행시간 설정이 없습니다.")

    schedule_times = sorted(schedule_times, key=lambda t: (t.hour, t.minute))

    threshold_dt = threshold_dt.replace(second=0, microsecond=0)
    start_date = threshold_dt.date()

    for day_offset in range(0, 366):
        base_date = start_date + timedelta(days=day_offset)

        for t in schedule_times:
            dt = datetime.combine(base_date, t).replace(second=0, microsecond=0)

            if dt <= threshold_dt:
                continue

            key = dt.strftime("%Y-%m-%d %H:%M")

            if key in occupied:
                continue

            return dt

    raise Exception("예약시간 자동 보정 실패: 1년 안에 가능한 예약시간을 찾지 못했습니다.")


def adjust_past_reserve_times(ws, wb):
    """
    E열 비고가 ok가 아닌 행 중 C열 예약시간이 현재보다 과거이거나 너무 가까우면
    D1/E1:I1 발행시간표 기준으로 다음 가능한 미래 시간으로 자동 보정하고 C열에 저장.

    기준:
    - 현재시각 + 5분 이하이면 과거/위험 시간으로 판단
    - 파일명 숫자 기준 오름차순으로 보정
    - 이미 미래 예약시간이 있는 행과 겹치지 않게 배정
    """
    daily_count, schedule_times = get_sheet_publish_schedule(ws)

    if not schedule_times:
        return False

    now = datetime.now()
    threshold = now + timedelta(minutes=5)

    rows_to_adjust = []
    occupied = set()

    for row in range(3, ws.max_row + 1):
        file_value = ws.cell(row=row, column=1).value

        if not file_value:
            continue

        status = ws.cell(row=row, column=5).value

        # ok는 이미 발행 성공한 것으로 보고 보정 대상에서 제외
        is_ok = status is not None and str(status).strip().lower() == "ok"

        reserve_value = ws.cell(row=row, column=3).value
        dt = normalize_reserve_datetime(reserve_value)

        if not dt:
            continue

        dt = dt.replace(second=0, microsecond=0)

        if is_ok:
            # ok 행의 예약시간도 중복 방지용으로 occupied에 추가
            occupied.add(dt.strftime("%Y-%m-%d %H:%M"))
            continue

        if dt <= threshold:
            rows_to_adjust.append((row, dt))
        else:
            occupied.add(dt.strftime("%Y-%m-%d %H:%M"))

    if not rows_to_adjust:
        return False

    rows_to_adjust.sort(
        key=lambda item: numeric_filename_key(ws.cell(row=item[0], column=1).value)
    )

    changed = False

    for row, old_dt in rows_to_adjust:
        new_dt = next_schedule_datetime_after(threshold, schedule_times, occupied)

        ws.cell(row=row, column=3).value = new_dt
        ws.cell(row=row, column=3).number_format = "yyyy-mm-dd hh:mm"

        occupied.add(new_dt.strftime("%Y-%m-%d %H:%M"))

        print(
            f"[{ws.title}] 과거 예약시간 자동 보정:",
            ws.cell(row=row, column=1).value,
            old_dt.strftime("%Y-%m-%d %H:%M"),
            "→",
            new_dt.strftime("%Y-%m-%d %H:%M")
        )

        changed = True

    if changed:
        save_workbook_safe(wb)

    return changed


# =========================================================
# 예약시간 자동 배정 규칙 v14 - D1 하루 최대 발행횟수 + E1 시작시간
# =========================================================
# 사용 규칙
# - C열 예약시간이 미래이면 그대로 둔다.
# - C열 예약시간이 비었거나 현재보다 과거/너무 가까우면 새 예약시간을 배정한다.
# - D1의 첫 번째 숫자는 하루 최대 발행횟수(1~6)이다.
# - E1은 첫 발행 시작시간이다. 비어 있으면 08:00을 기본값으로 쓴다.
# - 슬롯은 E1부터 +4시간 간격으로 D1개 생성한다.
#   예: D1=4, E1=09:00 → 09:00, 13:00, 17:00, 21:00
#   예: D1=6, E1=08:00 → 08:00, 12:00, 16:00, 20:00, 다음날 00:00, 다음날 04:00
# - 한 발행일에는 최대 D1개까지만 배정한다.
#   예: D1=4이고 그 발행일에 이미 2개가 예약되어 있으면, 그 발행일에는 2개만 더 넣고 다음 발행일로 넘어간다.
# - D1이 한 자리: 마지막 예약시간의 다음 슬롯부터 4시간 간격으로 배정한다.
# - D1이 두 자리이고 두 번째 글자가 1: 첫 번째 글자가 하루 최대 발행횟수(1~6)이며,
#   이미 예약된 발행일의 예약 개수가 D1보다 부족하면 그 발행일의 남은 슬롯부터 채운다.

AUTO_PUBLISH_INTERVAL_HOURS = 4
AUTO_PUBLISH_MAX_SLOTS = 6
AUTO_PUBLISH_SAFE_MINUTES = 5
DEFAULT_AUTO_PUBLISH_START_HOUR = 8

# Safety guard: repeated publish attempts can trigger Tistory captcha.
# D1 controls the normal publish count. Set the optional environment variable
# TSTORY_MAX_PUBLISH_ATTEMPTS_PER_RUN only for a temporary debugging cap.
RETRY_FAILED_ROWS = os.environ.get("TSTORY_RETRY_FAIL", "").strip().lower() in ("1", "true", "yes", "y")
try:
    MAX_PUBLISH_ATTEMPTS_PER_RUN = int(os.environ.get("TSTORY_MAX_PUBLISH_ATTEMPTS_PER_RUN", "9999") or "9999")
except Exception:
    MAX_PUBLISH_ATTEMPTS_PER_RUN = 9999
if MAX_PUBLISH_ATTEMPTS_PER_RUN < 1:
    MAX_PUBLISH_ATTEMPTS_PER_RUN = 1
_publish_attempts_this_run = 0
_RUN_LATER_REASON = "run:" + datetime.now().strftime("%Y-%m-%d %H:%M:%S")
_RUN_WORKING_REASON = "working:" + datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _clean_d1_rule_text(value):
    """D1 값을 '3', '31' 같은 숫자 문자열로 정리한다."""
    if value is None:
        return ""

    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value).strip()

    text = str(value).strip()

    # 엑셀에서 3.0처럼 들어온 경우 보정
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".", 1)[0]

    digits = "".join(re.findall(r"\d", text))
    return digits


def _parse_e1_start_time(value):
    """
    E1 첫 발행 시작시간을 datetime.time으로 변환한다.
    지원: 8, 08, 08:00, 8:30, 오전 8:00, 엑셀 시간값(0.3333 등)
    """
    if value is None or str(value).strip() == "":
        return datetime.strptime(f"{DEFAULT_AUTO_PUBLISH_START_HOUR:02d}:00", "%H:%M").time()

    if isinstance(value, datetime):
        return value.time().replace(second=0, microsecond=0)

    if hasattr(value, "hour") and hasattr(value, "minute"):
        return value.replace(second=0, microsecond=0)

    # 엑셀 시간값은 0~1 사이. 8, 9 같은 숫자는 시각으로 해석한다.
    if isinstance(value, (int, float)):
        num = float(value)
        if 0 <= num < 1:
            total_minutes = int(round(num * 24 * 60)) % (24 * 60)
            hour = total_minutes // 60
            minute = total_minutes % 60
            return datetime.strptime(f"{hour:02d}:{minute:02d}", "%H:%M").time()
        if num.is_integer() and 0 <= int(num) <= 23:
            return datetime.strptime(f"{int(num):02d}:00", "%H:%M").time()

    text = str(value).strip()
    text = text.replace("시", ":").replace("분", "")
    text = text.replace(".", ":")
    text = re.sub(r"\s+", "", text)

    is_pm = "오후" in text or "PM" in text.upper()
    is_am = "오전" in text or "AM" in text.upper()

    text = text.replace("오전", "").replace("오후", "")
    text = text.replace("AM", "").replace("PM", "").replace("am", "").replace("pm", "")

    # 8, 09 같은 단독 숫자는 시간으로 처리
    if re.fullmatch(r"\d{1,2}", text):
        hour = int(text)
        minute = 0
    else:
        m = re.search(r"(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?", text)
        if not m:
            print(f"E1 시작시간 인식 실패: {value} → 기본 {DEFAULT_AUTO_PUBLISH_START_HOUR:02d}:00 사용")
            return datetime.strptime(f"{DEFAULT_AUTO_PUBLISH_START_HOUR:02d}:00", "%H:%M").time()
        hour = int(m.group(1))
        minute = int(m.group(2))

    if is_pm and hour < 12:
        hour += 12
    if is_am and hour == 12:
        hour = 0

    if hour < 0 or hour > 23 or minute < 0 or minute > 59:
        print(f"E1 시작시간 범위 오류: {value} → 기본 {DEFAULT_AUTO_PUBLISH_START_HOUR:02d}:00 사용")
        return datetime.strptime(f"{DEFAULT_AUTO_PUBLISH_START_HOUR:02d}:00", "%H:%M").time()

    return datetime.strptime(f"{hour:02d}:{minute:02d}", "%H:%M").time()


def _get_schedule_start_time(ws):
    return _parse_e1_start_time(ws["E1"].value)


def get_sheet_publish_rule(ws):
    """
    D1 하루 발행횟수 + E1:I1 발행시간 해석.

    최종 규칙:
    - D1 첫 번째 숫자 = 하루 최대 발행횟수
    - 허용 범위 = 1~6
    - E1:I1 = 1~5번째 발행시간. D1=2이면 E1/F1 시간에 2번 발행
    - 한 발행일에는 daily_count(D1 첫 숫자)개까지만 배정
    - D1이 두 자리이고 두 번째 숫자가 1이면 기존 예약일의 빈 슬롯을 먼저 채움
    """
    raw = ws["D1"].value
    text = _clean_d1_rule_text(raw)

    if not text:
        daily_count = 1
        fill_underfilled_existing_day = False
    else:
        daily_count = int(text[0])
        fill_underfilled_existing_day = len(text) >= 2 and text[1] == "1"

    if daily_count <= 0:
        print(f"[{ws.title}] D1=0 - 이 시트는 업로드/예약 발행을 하지 않습니다.")
        return 0, [], False

    if daily_count > AUTO_PUBLISH_MAX_SLOTS:
        print(
            f"[{ws.title}] D1 하루 최대 발행횟수 {daily_count}회 입력 → "
            f"최대 {AUTO_PUBLISH_MAX_SLOTS}회까지만 허용하므로 {AUTO_PUBLISH_MAX_SLOTS}회로 제한"
        )
        daily_count = AUTO_PUBLISH_MAX_SLOTS

    schedule_times = []
    for col in range(5, 10):  # E:I
        t = parse_time_cell(ws.cell(row=1, column=col).value)
        if t is not None:
            schedule_times.append(t.replace(second=0, microsecond=0))

    if not schedule_times:
        schedule_times = [_get_schedule_start_time(ws)]

    if len(schedule_times) < daily_count:
        print(
            f"[{ws.title}] D1={daily_count}회지만 E1:I1 입력 시간이 {len(schedule_times)}개뿐입니다. "
            f"입력된 시간만 사용합니다."
        )
        daily_count = len(schedule_times)

    schedule_times = schedule_times[:daily_count]

    print(
        f"[{ws.title}] D1/E1:I1 발행규칙: 하루 최대 {daily_count}회 / "
        + ", ".join(t.strftime("%H:%M") for t in schedule_times)
        + (" / 기존 예약일 빈 슬롯 먼저 채움" if fill_underfilled_existing_day else "")
    )

    return daily_count, schedule_times, fill_underfilled_existing_day


def get_sheet_publish_schedule(ws):
    """기존 호출부 호환용. D1과 E1:I1을 사용한다."""
    daily_count, schedule_times, _ = get_sheet_publish_rule(ws)
    return daily_count, schedule_times


def _dt_key(dt):
    return dt.replace(second=0, microsecond=0).strftime("%Y-%m-%d %H:%M")


def _publish_cycle_date(dt, start_time):
    """
    E1 시작시간부터 다음 발행일 시작 전까지를 하나의 발행일로 본다.
    예: E1=08:00이면 00:00, 04:00 → 전날 발행일 소속.
    예: E1=09:00이면 01:00, 05:00 → 전날 발행일 소속.
    """
    dt = dt.replace(second=0, microsecond=0)
    current_t = dt.time().replace(second=0, microsecond=0)
    if current_t < start_time:
        return dt.date() - timedelta(days=1)
    return dt.date()


def _slot_datetimes_for_cycle_date(cycle_date, schedule_times):
    """발행일 cycle_date의 E1:I1 시간표 슬롯을 생성."""
    if not schedule_times:
        return []

    start_time = schedule_times[0]
    slots = []

    for t in schedule_times:
        slot_date = cycle_date
        if t < start_time:
            slot_date = cycle_date + timedelta(days=1)
        slots.append(datetime.combine(slot_date, t).replace(second=0, microsecond=0))

    return slots


def _is_ok_status(value):
    return value is not None and str(value).strip().lower() == "ok"


def _is_replace_status(value):
    return value is not None and str(value).strip().lower() == "rep"


def _is_retry_blocked_status(value, reason=None):
    if value is None:
        return False
    status = str(value).strip().lower()
    if status != "working" or RETRY_FAILED_ROWS:
        return False
    # Only block rows marked working by this same process. If a previous run
    # crashed and left E=working, retry it on the next run.
    return str(reason or "").strip() == _RUN_WORKING_REASON


def _is_later_status(value):
    return value is not None and str(value).strip().lower() == "later"


def _is_later_blocked_today(ws, row):
    if not _is_later_status(ws.cell(row=row, column=5).value):
        return False
    return str(ws.cell(row=row, column=6).value or "").strip() == _RUN_LATER_REASON


def _collect_schedule_state(ws, rows_to_reassign=None, start_time=None):
    """
    재배정 대상 행을 제외하고, 엑셀에 이미 있는 예약시간을 수집한다.
    이미 예약된 시간은 그대로 유지하고 새 배정에서 피하기 위함.
    """
    if start_time is None:
        start_time = _get_schedule_start_time(ws)

    if rows_to_reassign is None:
        rows_to_reassign = set()
    else:
        rows_to_reassign = set(rows_to_reassign)

    occupied = set()
    occupied_by_cycle = {}
    existing_datetimes = []

    for row in range(3, ws.max_row + 1):
        if row in rows_to_reassign:
            continue

        file_value = ws.cell(row=row, column=1).value
        if not file_value:
            continue

        dt = normalize_reserve_datetime(ws.cell(row=row, column=3).value)
        if not dt:
            continue

        dt = dt.replace(second=0, microsecond=0)
        key = _dt_key(dt)
        cycle_date = _publish_cycle_date(dt, start_time)

        occupied.add(key)
        occupied_by_cycle.setdefault(cycle_date, set()).add(key)
        existing_datetimes.append(dt)

    return occupied, occupied_by_cycle, existing_datetimes


def _generate_auto_reserve_datetimes(ws, rows_to_fill):
    """blank/past 행에 새로 넣을 예약시간을 생성한다."""
    rows_to_fill = list(rows_to_fill)
    if not rows_to_fill:
        return []

    daily_count, schedule_times, fill_underfilled = get_sheet_publish_rule(ws)
    if daily_count <= 0 or not schedule_times:
        return []
    start_time = schedule_times[0]
    occupied, occupied_by_cycle, existing_datetimes = _collect_schedule_state(ws, rows_to_fill, start_time)

    now = datetime.now().replace(second=0, microsecond=0)
    threshold = now + timedelta(minutes=AUTO_PUBLISH_SAFE_MINUTES)

    result = []

    def add_candidate(dt):
        if len(result) >= len(rows_to_fill):
            return False

        dt = dt.replace(second=0, microsecond=0)

        if dt <= threshold:
            return False

        key = _dt_key(dt)
        if key in occupied:
            return False

        cycle_date = _publish_cycle_date(dt, start_time)
        current_count = len(occupied_by_cycle.get(cycle_date, set()))

        if current_count >= daily_count:
            return False

        result.append(dt)
        occupied.add(key)
        occupied_by_cycle.setdefault(cycle_date, set()).add(key)
        existing_datetimes.append(dt)
        return True

    # D1 두 글자 + 두 번째 글자가 1이면, 이미 예약된 발행일 중 부족한 날짜부터 채움.
    if fill_underfilled and occupied_by_cycle:
        print(f"[{ws.title}] D1 두 자리 규칙 적용: 기존 예약 발행일의 빈 슬롯부터 채움")

        for cycle_date in sorted(occupied_by_cycle.keys()):
            if len(result) >= len(rows_to_fill):
                break

            if len(occupied_by_cycle.get(cycle_date, set())) >= daily_count:
                continue

            for slot_dt in _slot_datetimes_for_cycle_date(cycle_date, schedule_times):
                add_candidate(slot_dt)
                if len(result) >= len(rows_to_fill):
                    break

    # 아직 부족하면 마지막 예약시간의 다음 슬롯부터 새로 배정.
    if len(result) < len(rows_to_fill):
        start_after_dt = None

        if existing_datetimes:
            latest_dt = max(existing_datetimes).replace(second=0, microsecond=0)
            latest_cycle = _publish_cycle_date(latest_dt, start_time)
            start_cycle_date = latest_cycle
            start_after_dt = latest_dt

            latest_cycle_count = len(occupied_by_cycle.get(latest_cycle, set()))
            latest_cycle_remaining = max(0, daily_count - latest_cycle_count)
            print(
                f"[{ws.title}] 마지막 예약 발행일 {latest_cycle.strftime('%Y-%m-%d')} "
                f"기존 예약 {latest_cycle_count}/{daily_count}개 "
                f"→ 이 발행일 남은 슬롯 {latest_cycle_remaining}개만 사용"
            )

            preview_next = None
            preview_offset = 0
            while preview_next is None and preview_offset < 730:
                preview_cycle = start_cycle_date + timedelta(days=preview_offset)
                for preview_slot in _slot_datetimes_for_cycle_date(preview_cycle, schedule_times):
                    preview_slot = preview_slot.replace(second=0, microsecond=0)
                    if preview_slot <= latest_dt:
                        continue
                    if preview_slot <= threshold:
                        continue
                    if _dt_key(preview_slot) in occupied:
                        continue
                    if len(occupied_by_cycle.get(_publish_cycle_date(preview_slot, start_time), set())) >= daily_count:
                        continue
                    preview_next = preview_slot
                    break
                preview_offset += 1

            print(
                f"[{ws.title}] 마지막 예약시간:",
                latest_dt.strftime("%Y-%m-%d %H:%M"),
                "→ 다음 슬롯부터 새 예약:",
                preview_next.strftime("%Y-%m-%d %H:%M") if preview_next else "계산 중"
            )
        else:
            start_cycle_date = _publish_cycle_date(threshold, start_time)
            print(f"[{ws.title}] 기존 예약시간 없음 - E1 시작시간 기준 가능한 첫 슬롯부터 자동 배정")

        day_offset = 0
        while len(result) < len(rows_to_fill) and day_offset < 730:
            cycle_date = start_cycle_date + timedelta(days=day_offset)
            for slot_dt in _slot_datetimes_for_cycle_date(cycle_date, schedule_times):
                slot_dt = slot_dt.replace(second=0, microsecond=0)

                if start_after_dt is not None and slot_dt <= start_after_dt:
                    continue

                add_candidate(slot_dt)
                if len(result) >= len(rows_to_fill):
                    break
            day_offset += 1

    if len(result) < len(rows_to_fill):
        raise Exception("자동 예약시간 생성 실패: 2년 안에 가능한 예약시간을 찾지 못했습니다.")

    return result


def prefill_blank_reserve_times_after_ok(ws, wb):
    """
    새 예약시간 규칙 적용.

    대상:
    - E열 비고가 ok가 아닌 행
    - C열 예약시간이 비어 있는 행
    - C열 예약시간이 현재+5분 이하인 과거/위험 시간 행

    미래 예약시간이 이미 있으면 절대 변경하지 않는다.
    """
    daily_count, schedule_times, fill_underfilled = get_sheet_publish_rule(ws)
    if daily_count <= 0:
        return daily_count, schedule_times
    threshold = datetime.now().replace(second=0, microsecond=0) + timedelta(minutes=AUTO_PUBLISH_SAFE_MINUTES)

    rows_to_fill = []
    row_reasons = {}

    for row in range(3, ws.max_row + 1):
        file_value = ws.cell(row=row, column=1).value
        if not file_value:
            continue

        status = ws.cell(row=row, column=5).value
        if _is_ok_status(status):
            continue
        if _is_replace_status(status):
            continue
        if _is_later_blocked_today(ws, row):
            continue

        reserve_value = ws.cell(row=row, column=3).value
        dt = normalize_reserve_datetime(reserve_value)

        if not dt:
            rows_to_fill.append(row)
            row_reasons[row] = "빈 예약시간"
            continue

        dt = dt.replace(second=0, microsecond=0)
        if dt <= threshold:
            rows_to_fill.append(row)
            row_reasons[row] = f"과거 예약시간 {dt.strftime('%Y-%m-%d %H:%M')}"
            continue

        # 미래 예약시간은 그대로 둔다.

    if not rows_to_fill:
        return daily_count, schedule_times

    rows_to_fill.sort(key=lambda r: numeric_filename_key(ws.cell(row=r, column=1).value))
    auto_datetimes = _generate_auto_reserve_datetimes(ws, rows_to_fill)

    for row, dt in zip(rows_to_fill, auto_datetimes):
        cell = ws.cell(row=row, column=3)
        old_reason = row_reasons.get(row, "재배정")
        cell.value = dt
        cell.number_format = "yyyy-mm-dd hh:mm"

        print(
            f"[{ws.title}] C{row} 예약시간 자동 배정:",
            ws.cell(row=row, column=1).value,
            f"({old_reason})",
            "→",
            dt.strftime("%Y-%m-%d %H:%M")
        )

    save_workbook_safe(wb)
    return daily_count, schedule_times


def adjust_past_reserve_times(ws, wb):
    """
    과거 예약시간 보정은 prefill_blank_reserve_times_after_ok()에서 blank와 함께 처리한다.
    기존 호출부 호환용으로 한 번 더 점검만 수행한다.
    """
    before = []
    threshold = datetime.now().replace(second=0, microsecond=0) + timedelta(minutes=AUTO_PUBLISH_SAFE_MINUTES)

    for row in range(3, ws.max_row + 1):
        file_value = ws.cell(row=row, column=1).value
        if not file_value:
            continue
        status = ws.cell(row=row, column=5).value
        if _is_ok_status(status):
            continue
        if _is_replace_status(status):
            continue
        dt = normalize_reserve_datetime(ws.cell(row=row, column=3).value)
        if dt and dt.replace(second=0, microsecond=0) <= threshold:
            before.append(row)

    if not before:
        return False

    prefill_blank_reserve_times_after_ok(ws, wb)
    return True


# =========================================================
# 메인
# =========================================================

def process_sheet(driver, wb, ws):
    global _publish_attempts_this_run

    """
    시트 하나 처리.
    시트명은 T 또는 t로 시작하는 시트만 main에서 넘겨준다.
    """
    path2_name = str(ws["B1"].value).strip()
    blog_name = str(ws["C1"].value).strip()

    # B1 자체가 실제 데이터 폴더. 디버그/백업도 B1 아래에 생성.
    html_folder = str(get_b1_data_folder(ws))
    set_debug_dir_for_sheet("", html_folder)

    home_topic = ws["J1"].value
    home_topic = str(home_topic).strip() if home_topic is not None and str(home_topic).strip() else "건강"

    # html_folder는 위에서 B1 실제 데이터 폴더로 설정됨

    global BLOG_WRITE_URL
    BLOG_WRITE_URL = f"https://{blog_name}.tistory.com/manage/post"

    # 엑셀 구조:
    # B1=실제 데이터 폴더 / C1=블로그이름
    # D1=하루 예약 슬롯 수 / E1:I1=1~5번째 발행시간 / J1=홈주제
    # A열 파일명 / B열 키워드 / C열 예약시간 / D열 제목 / E열 비고 / F열 실패이유
    ws.cell(row=2, column=1).value = "파일이름"
    ws.cell(row=2, column=2).value = "키워드"
    ws.cell(row=2, column=3).value = "예약시간"
    ws.cell(row=2, column=4).value = "제목"
    ws.cell(row=2, column=5).value = "비고"
    ws.cell(row=2, column=6).value = "실패이유"

    print("=" * 70)
    print("시트 작업 시작:", ws.title)
    print("엑셀 파일:", EXCEL_FILE)
    print("데이터 폴더:", html_folder)
    print("글쓰기 주소:", BLOG_WRITE_URL)
    print("홈주제:", home_topic)
    print("크롬 프로필:", CHROME_PROFILE_DIR)
    print("디버그 폴더:", DEBUG_DIR)
    print("대표이미지 폴더:", THUMB_DIR)
    print("본문이미지 폴더:", BODY_IMAGE_DIR)

    uploaded_count = 0
    skipped_count = 0
    failed_count = 0

    # B1 데이터 폴더에 새 HTML 파일이 있으면 엑셀에 먼저 추가
    added_rows = sync_data_html_files_to_excel(ws, wb, html_folder)

    if added_rows:
        print(f"[{ws.title}] 새 파일 {len(added_rows)}개 추가 완료")


    # C열 예약시간이 비어 있고 E열 비고가 ok가 아니면, 마지막 ok 다음 날짜부터 자동으로 써 넣고 저장
    daily_count, schedule_times = prefill_blank_reserve_times_after_ok(ws, wb)
    rep_rows = [
        r for r in range(3, ws.max_row + 1)
        if ws.cell(row=r, column=1).value and _is_replace_status(ws.cell(row=r, column=5).value)
    ]

    if daily_count <= 0 and not rep_rows:
        print(f"[{ws.title}] D1=0 - 이 시트 작업을 건너뜁니다.")
        return
    if daily_count <= 0 and rep_rows:
        print(f"[{ws.title}] D1=0 - 새 발행은 건너뛰고 rep 수정 {len(rep_rows)}개만 처리합니다")
    adjust_past_reserve_times(ws, wb)

    if schedule_times:
        print("하루 발행횟수:", daily_count)
        print("자동 발행시간:", ", ".join(t.strftime("%H:%M") for t in schedule_times))
    else:
        print("자동 발행시간 설정 없음: C열 예약시간을 직접 사용합니다.")

    # 행 작업에서 글쓰기 주소로 이동하므로, 시트 시작 시 중복 이동/로그인 확인은 생략
    rows_sorted = [
        r for r in range(3, ws.max_row + 1)
        if ws.cell(row=r, column=1).value
    ]
    rows_sorted.sort(
        key=lambda r: numeric_filename_key(ws.cell(row=r, column=1).value)
    )

    for row in rows_sorted:
        try:
            if not ensure_driver_alive(driver):
                raise Exception("크롬 세션이 끊겼습니다. 크롬을 닫지 말고 다시 실행하세요.")

            file_cell_value = ws.cell(row=row, column=1).value
            keyword_value = ws.cell(row=row, column=2).value
            reserve_time = ws.cell(row=row, column=3).value
            status_value = ws.cell(row=row, column=5).value

            if not file_cell_value:
                continue
            replace_mode = _is_replace_status(status_value)
            if daily_count <= 0 and not replace_mode:
                skipped_count += 1
                continue

            # E열 비고가 ok이면 이미 성공한 글이므로 건너뜀
            if status_value is not None and str(status_value).strip().lower() == "ok":
                skipped_count += 1
                continue
            if _is_retry_blocked_status(status_value, ws.cell(row=row, column=6).value):
                skipped_count += 1
                print(f"[{ws.title}] 건너뜀: {file_cell_value} / E열 비고={status_value} (재시도 차단)")
                continue
            if _is_later_blocked_today(ws, row):
                skipped_count += 1
                print(f"[{ws.title}] 건너뜀: {file_cell_value} / E열 비고=later")
                continue
            if _publish_attempts_this_run >= MAX_PUBLISH_ATTEMPTS_PER_RUN:
                print(
                    f"[{ws.title}] 이번 실행 발행 제한 "
                    f"{MAX_PUBLISH_ATTEMPTS_PER_RUN}건 도달 - 작업 종료"
                )
                break
            _publish_attempts_this_run += 1

            html_filename = normalize_html_filename(file_cell_value)
            html_path = os.path.join(html_folder, html_filename)

            print("=" * 50)
            print(f"[{ws.title}] 작업 시작:", html_filename)

            title, html_text, first_img, tags_text = parse_html(html_path)
            lookup_title = str(ws.cell(row=row, column=4).value or "").strip() or title
            html_text = remove_blank_tracking_images_from_html(html_text)

            copy_tags_text = extract_bottom_12_tags_from_html_text(html_text)
            html_text = remove_duplicate_tag_plain_from_html(html_text)
            html_text = remove_tistory_source_attribution_from_html_text(html_text)

            # 본문 하단 태그 영역은 원본 그대로 표시한다. 태그 입력란에는
            # 같은 내용을 추출해 사용하고, 실패하면 parse_html() 결과를 쓴다.
            tags_text = clean_tags_text(copy_tags_text) or clean_tags_text(tags_text)

            thumb_path = make_thumb_from_html_image(first_img, html_folder, title)

            # 제목/비고는 작업 시작 직후 저장
            ws.cell(row=row, column=4).value = title
            if replace_mode:
                ws.cell(row=row, column=5).value = "rep"
                ws.cell(row=row, column=6).value = "rep working:" + datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            else:
                ws.cell(row=row, column=5).value = "working"
                ws.cell(row=row, column=6).value = _RUN_WORKING_REASON
            save_workbook_safe(wb)

            if replace_mode:
                edit_url = find_existing_post_edit_url(driver, blog_name, lookup_title)
                safe_get(driver, edit_url)
            else:
                safe_get(driver, BLOG_WRITE_URL)
            wait_login(driver)
            wait_page_ready(driver)
            inject_xhr_interceptor(driver)  # 이미지 업로드 URL 인터셉터 주입

            # 임시저장 팝업이 연속으로 뜨는 경우까지 모두 취소 후 제목 입력
            try:
                cancel_all_saved_draft_popups(driver)
            except NameError:
                safe_dismiss_alert(driver)
                cancel_saved_draft_popup(driver)

            # 시작 상태를 기본모드로 맞춘 뒤, 제목 입력
            ensure_basic_mode(driver)

            print("제목 입력 단계 시작")
            input_title(driver, title)

            # 핵심 변경:
            # 1) 본문 HTML에서 이미지 태그를 먼저 제거하고 파일로 저장
            # 2) 이미지 제거 HTML만 HTML 모드에 입력
            # 3) 기본모드 전환 후 저장된 이미지를 툴바로 다시 삽입
            # 하단 태그/출처 정리는 위에서 이미 한 번 완료했다.
            html_text, body_image_paths = save_and_remove_body_images_for_toolbar(
                html_text,
                title,
                html_folder=html_folder
            )

            ws.cell(row=row, column=7).value = (f"toolbar-webp:{len(body_image_paths)}" if CONVERT_BODY_IMAGES_TO_WEBP else f"toolbar:{len(body_image_paths)}") if body_image_paths else "none"
            print(f"[{ws.title}] 이미지종류 기록:", ws.cell(row=row, column=7).value)

            input_body(driver, html_text)

            body_complete = verify_body_inserted_before_publish(
                driver,
                allow_hidden_codemirror=False,
                expected_html=html_text,
            )
            if not body_complete:
                print("본문 뒷부분 누락 감지 - 원본 HTML 전체를 기본모드에 자동 재입력")
                if not clear_and_insert_body_via_contenteditable(driver, html_text):
                    raise Exception("본문 원본 HTML 자동 재입력 실패 - 발행 중단")
                body_complete = verify_body_inserted_before_publish(
                    driver,
                    allow_hidden_codemirror=False,
                    expected_html=html_text,
                )
                if not body_complete:
                    raise Exception("본문 원본 HTML 재입력 후에도 뒷부분 누락 - 발행 중단")
                print("본문 원본 HTML 자동 복구 완료 - 마지막 문단 확인됨")

            if not verify_body_rendered_as_html(driver, context="본문 입력 직후"):
                raise Exception("본문 HTML이 기본모드에서 텍스트로 보입니다 - 발행 중단")

            if body_image_paths and not verify_body_image_markers_before_upload(driver, len(body_image_paths)):
                print("기본모드 marker 없음 - 이미지 업로드 전 marker 포함 본문을 기본모드에 보정 입력")
                if not clear_and_insert_body_via_contenteditable(driver, html_text):
                    raise Exception("본문 이미지 marker 보정 입력 실패 - 이미지 업로드를 시작하지 않고 중단")
                if not verify_body_image_markers_before_upload(driver, len(body_image_paths)):
                    raise Exception("본문 이미지 marker가 기본모드 본문에 없어 이미지 업로드를 시작하지 않고 중단")
                if not verify_body_rendered_as_html(driver, context="marker 보정 후"):
                    raise Exception("본문 HTML이 보정 후에도 텍스트로 보입니다 - 발행 중단")

            inserted_body_images = insert_saved_body_images_in_basic_mode(driver, body_image_paths)
            if body_image_paths and inserted_body_images < len(body_image_paths):
                raise Exception(
                    f"본문 이미지 기본모드 삽입 실패 - {inserted_body_images}/{len(body_image_paths)}개만 삽입됨"
                )

            if body_image_paths:
                print("본문 이미지 marker 자리 교체 완료 - 전체 본문 재입력 생략")

            if not verify_body_inserted_before_publish(driver, expected_html=html_text):
                raise Exception("이미지 삽입 후 본문 확인 실패 - 빈 글 발행 방지를 위해 중단")
            if not verify_body_rendered_as_html(driver, context="이미지 삽입 후"):
                raise Exception("이미지 삽입 후 본문 HTML이 텍스트로 보입니다 - 발행 중단")

            if not verify_body_layout_before_publish(driver):
                raise Exception("본문 배치 확인 실패 - 이미지가 글보다 먼저 있거나 marker가 남아 있어 발행 중단")

            if not input_tags(driver, tags_text):
                if replace_mode:
                    print("rep 수정: 태그 입력칸을 찾지 못해 기존 태그 유지 후 저장 계속")
                else:
                    raise Exception("태그 입력/검증 실패 - 태그 누락 방지를 위해 발행 중단")
            close_editor_image_overlay(driver)  # 발행 전 이미지 편집 레이어 닫기
            if replace_mode:
                update_publish_without_reserve(driver, thumb_path, home_topic, reserve_time)
            else:
                reserve_publish(driver, reserve_time, thumb_path, home_topic)

            ws.cell(row=row, column=4).value = title
            ws.cell(row=row, column=5).value = "ok"
            ws.cell(row=row, column=6).value = ""
            save_workbook_safe(wb)

            uploaded_count += 1
            print(f"[{ws.title}] 성공")
            time.sleep(0.08)

        except Exception as e:
            failed_count += 1
            err = str(e)
            print(f"[{ws.title}] 실패:", err)
            traceback.print_exc()

            try:
                if _is_replace_status(status_value):
                    ws.cell(row=row, column=5).value = "rep"
                else:
                    ws.cell(row=row, column=5).value = "fail"
                ws.cell(row=row, column=6).value = format_fail_reason(err)
                save_workbook_safe(wb)
            except Exception:
                pass

    print(f"시트 작업 완료: {ws.title} / 업로드 {uploaded_count}개, 건너뜀 {skipped_count}개, 실패 {failed_count}개")



# =========================================================
# v16 WebP 실제 업로드 검증/강제 패치
# - WebP 모드에서 PNG/JPG가 에디터에 들어가면 즉시 실패시킨다.
# - 업로드 직전 send_keys 경로도 다시 WebP로 보정한다.
# =========================================================

def collect_tistory_editor_image_attrs(driver):
    """현재 티스토리 에디터 안의 본문 이미지 후보 속성을 수집한다."""
    driver.switch_to.default_content()
    try:
        return driver.execute_script(r"""
            const out = [];
            function visible(el) {
                try {
                    const r = el.getBoundingClientRect();
                    return r.width > 10 && r.height > 10;
                } catch(e) { return false; }
            }
            function collect(doc, where) {
                try {
                    Array.from(doc.querySelectorAll('img')).forEach((img, i) => {
                        const src = img.currentSrc || img.src || img.getAttribute('src') || '';
                        const filename = img.getAttribute('data-filename') || img.getAttribute('data-file-name') || img.getAttribute('alt') || '';
                        const cls = img.className || '';
                        const r = img.getBoundingClientRect();
                        const isEditorImage =
                            src.includes('kakaocdn.net') ||
                            src.includes('tistory') ||
                            filename.match(/\.(png|jpe?g|webp|gif)(\?|$)/i) ||
                            img.closest('[contenteditable="true"]') ||
                            img.closest('.tt_article_useless_p_margin') ||
                            img.closest('.contents_style');
                        if (isEditorImage) {
                            out.push({
                                where, i,
                                src,
                                filename,
                                alt: img.getAttribute('alt') || '',
                                cls,
                                w: r.width,
                                h: r.height,
                                visible: visible(img),
                                outer: (img.outerHTML || '').slice(0, 500)
                            });
                        }
                    });
                } catch(e) {}
            }
            collect(document, 'main');
            Array.from(document.querySelectorAll('iframe')).forEach((fr, idx) => {
                try {
                    const doc = fr.contentDocument;
                    if (doc) collect(doc, 'iframe:' + idx);
                } catch(e) {}
            });
            return out;
        """) or []
    except Exception as e:
        print("본문 이미지 속성 수집 실패:", str(e)[:120])
        return []


def verify_tistory_recent_body_images_are_webp(driver, expected_count=1, strict=True):
    """
    방금 삽입된 본문 이미지가 실제로 WebP 파일명으로 들어갔는지 확인한다.
    Tistory CDN src가 img.png로 보일 수 있어도 data-filename이 .webp면 통과,
    data-filename/alt/outerHTML에 .png/.jpg가 남으면 실패 처리한다.
    """
    if not CONVERT_BODY_IMAGES_TO_WEBP or not expected_count:
        return True

    attrs = collect_tistory_editor_image_attrs(driver)
    # 너무 작은 아이콘 제외, 본문 이미지 후보만 후순위에서 확인
    candidates = [a for a in attrs if (a.get('w') or 0) >= 80 or (a.get('h') or 0) >= 80 or a.get('filename')]
    if not candidates:
        print("⚠️ WebP 검증: 본문 이미지 후보를 찾지 못함")
        if strict:
            raise Exception("본문 이미지 WebP 검증 실패 - 에디터 이미지 후보 없음")
        return False

    recent = candidates[-int(expected_count):]
    bad = []
    for a in recent:
        filename = (a.get('filename') or '').lower()
        alt = (a.get('alt') or '').lower()
        outer = (a.get('outer') or '').lower()
        src = (a.get('src') or '').lower()

        has_webp_name = filename.endswith('.webp') or '.webp' in filename or '.webp' in alt or 'data-filename="' in outer and '.webp' in outer
        has_bad_name = (
            filename.endswith('.png') or filename.endswith('.jpg') or filename.endswith('.jpeg') or
            '.png' in filename or '.jpg' in filename or '.jpeg' in filename or
            'data-filename="' in outer and ('.png' in outer or '.jpg' in outer or '.jpeg' in outer)
        )

        # Tistory/Kakao CDN src가 img.png로 rewrite 되는 경우가 있어 src만으로는 실패 처리하지 않는다.
        if has_bad_name or not has_webp_name:
            bad.append(a)

    if bad:
        print("❌ WebP 검증 실패 - PNG/JPG 흔적 감지:")
        for a in bad:
            print("   -", {k: a.get(k) for k in ('where','filename','src','w','h')})
        if strict:
            raise Exception("본문 이미지가 WebP가 아니라 PNG/JPG로 들어갔습니다. data-filename 확인 필요")
        return False

    print(f"✅ 본문 이미지 WebP 실제 삽입 확인: {len(recent)}개")
    return True


# send_keys 직전에도 WebP 경로만 통과시키는 강제 wrapper
_orig_send_image_path_to_file_input_anywhere_v16 = send_image_path_to_file_input_anywhere

def send_image_path_to_file_input_anywhere(driver, image_path, preferred_inputs=None):
    if CONVERT_BODY_IMAGES_TO_WEBP:
        wp = ensure_body_upload_path_is_webp(image_path)
        if not wp or not os.path.exists(wp) or not str(wp).lower().endswith('.webp'):
            print("본문 이미지 WebP 강제 실패 - 업로드 차단:", image_path)
            return False
        image_path = wp
        print("본문 이미지 업로드 파일 WebP 확인:", image_path)
    return _orig_send_image_path_to_file_input_anywhere_v16(driver, image_path, preferred_inputs=preferred_inputs)


# 기존 삽입 함수 실행 후 실제 에디터 data-filename까지 검증한다.
_orig_insert_saved_body_images_in_basic_mode_v16 = insert_saved_body_images_in_basic_mode

def insert_saved_body_images_in_basic_mode(driver, image_paths):
    converted_paths = []
    for p in image_paths or []:
        wp = ensure_body_upload_path_is_webp(p)
        if wp and os.path.exists(wp):
            converted_paths.append(wp)
    if CONVERT_BODY_IMAGES_TO_WEBP:
        for p in converted_paths:
            if not str(p).lower().endswith('.webp'):
                raise Exception(f"WebP 아닌 본문 이미지 경로 감지: {p}")
    inserted = _orig_insert_saved_body_images_in_basic_mode_v16(driver, converted_paths)
    if converted_paths and inserted >= len(converted_paths):
        verify_tistory_recent_body_images_are_webp(driver, expected_count=len(converted_paths), strict=True)
    return inserted


# 대표이미지도 업로드 직전 WebP 경로만 허용한다.
_orig_upload_thumbnail_v16 = upload_thumbnail

def upload_thumbnail(driver, thumb_path):
    if thumb_path and CONVERT_THUMB_IMAGE_TO_WEBP:
        try:
            if not str(thumb_path).lower().endswith('.webp'):
                with open(thumb_path, 'rb') as f:
                    data = f.read()
                stem = sanitize_filename(os.path.splitext(os.path.basename(thumb_path))[0])
                webp_path = os.path.join(THUMB_DIR, f"{stem}.webp")
                save_image_bytes_to_webp_path(data, webp_path, quality=THUMB_WEBP_QUALITY, lossless=THUMB_WEBP_LOSSLESS)
                print("대표이미지 업로드 직전 WebP 변환:", thumb_path, "→", webp_path)
                thumb_path = webp_path
            if not str(thumb_path).lower().endswith('.webp'):
                print("대표이미지 WebP 아님 - 업로드 차단:", thumb_path)
                return False
            print("대표이미지 업로드 파일 WebP 확인:", thumb_path)
        except Exception as e:
            print("대표이미지 WebP 강제 변환 실패 - 업로드 차단:", str(e)[:120])
            return False
    return _orig_upload_thumbnail_v16(driver, thumb_path)


def main():
    os.makedirs(BODY_IMAGE_DIR, exist_ok=True)
    os.makedirs(THUMB_DIR, exist_ok=True)
    os.makedirs(DEBUG_DIR, exist_ok=True)

    wb = load_workbook_resilient(EXCEL_FILE)

    target_sheets = [
        ws for ws in wb.worksheets
        if str(ws.title).lower().startswith("t")
    ]

    if not target_sheets:
        print("실행할 시트가 없습니다. 시트 이름이 T 또는 t로 시작해야 합니다.")
        input("엔터 누르면 종료")
        return

    print("실행 대상 시트:", ", ".join(ws.title for ws in target_sheets))

    # Any precheck below can add rows or change status/reservation cells.
    # Preserve the original workbook first in one predictable global folder.
    backup_excel()

    # 크롬을 열기 전에 먼저 엑셀/data 검사
    print("업로드 대상 확인 중...")

    precheck_results = []
    total_work_count = 0

    for ws in target_sheets:
        info = prepare_sheet_before_chrome(wb, ws)
        precheck_results.append(info)
        total_work_count += info["count"]

        print(f"[{ws.title}] 업로드 대상:", info["count"], "개")

    save_workbook_safe(wb)

    if total_work_count == 0:
        print("업로드할 글이 없습니다.")
        print("모든 대상 행의 E열 비고가 ok이거나, B1 데이터 폴더에 새 HTML 파일이 없습니다.")
        print("크롬을 열지 않고 종료합니다.")
        input("엔터 누르면 종료")
        return

    # 기본은 Chrome 창을 한 번만 띄운다. 로그인/캡챠는 실제 작업용 창의
    # wait_login()에서 처리한다. 사전 로그인 창이 꼭 필요하면
    # TSTORY_PRELOGIN=1 환경변수를 켠다.
    if str(os.environ.get("TSTORY_PRELOGIN", "")).strip().lower() in ("1", "true", "yes", "y"):
        login_info = next((info for info in precheck_results if info.get("count", 0) > 0), None)
        if login_info:
            login_url = f"https://{login_info['blog_name']}.tistory.com/manage/post"
            ensure_tistory_login_with_playwright(login_url)
    else:
        print("사전 로그인 확인 생략: 작업용 Chrome 창에서 로그인/인증을 처리합니다.")

    # 크롬은 실제 업로드 대상이 있을 때만 실행
    print("크롬 여는 중...")
    chrome_started_at = time.time()
    driver = create_driver()
    print(f"크롬 열기 완료 ({time.time() - chrome_started_at:.1f}초)")

    try:
        # Show the login screen immediately. Previously the first sheet/file
        # preprocessing ran before navigation, leaving a blank Chrome window.
        login_info = next((info for info in precheck_results if info.get("count", 0) > 0), None)
        if login_info:
            login_url = f"https://{login_info['blog_name']}.tistory.com/manage/posts"
            print("크롬 실행 직후 로그인 페이지 이동:", login_url)
            login_started_at = time.time()
            safe_get(driver, login_url)
            wait_login(driver)
            print(f"초기 로그인 확인 완료 ({time.time() - login_started_at:.1f}초)")

        for ws in target_sheets:
            process_sheet(driver, wb, ws)

        print("모든 T/t 시트 작업 완료")

    finally:
        try:
            driver.quit()
        except Exception:
            pass

    input("엔터 누르면 종료")




# ─────────────────────────────────────────────────────────
# v17/v18: PNG/JPG 감지 시 자동 재시도 1회
# ─────────────────────────────────────────────────────────
def remove_recent_non_webp_editor_images(driver, limit=None):
    """
    에디터(main + iframe)의 최근 이미지 중 data-filename/outerHTML 기준으로 png/jpg 흔적이 있는 이미지를 제거한다.
    limit를 주면 뒤에서부터 최대 limit개까지만 제거한다.
    """
    try:
        removed = driver.execute_script(r"""
            const limit = arguments[0];
            function collectTargets(doc, where) {
                const arr = [];
                try {
                    Array.from(doc.querySelectorAll('img')).forEach((img, i) => {
                        const outer = (img.outerHTML || '').toLowerCase();
                        const filename = (img.getAttribute('data-filename') || img.getAttribute('data-file-name') || img.getAttribute('alt') || '').toLowerCase();
                        const src = (img.currentSrc || img.src || img.getAttribute('src') || '').toLowerCase();
                        const r = img.getBoundingClientRect();
                        const looksEditor = src.includes('kakaocdn.net') || src.includes('tistory') || !!img.closest('[contenteditable="true"]') || !!img.closest('.tt_article_useless_p_margin') || !!img.closest('.contents_style');
                        const bad = filename.endsWith('.png') || filename.endsWith('.jpg') || filename.endsWith('.jpeg') ||
                                    filename.includes('.png') || filename.includes('.jpg') || filename.includes('.jpeg') ||
                                    (outer.includes('data-filename="') && (outer.includes('.png') || outer.includes('.jpg') || outer.includes('.jpeg')));
                        if (looksEditor && bad) arr.push({img, where, i, y: r.y || 0, x: r.x || 0, filename, src});
                    });
                } catch(e) {}
                return arr;
            }
            const all = [];
            all.push(...collectTargets(document, 'main'));
            Array.from(document.querySelectorAll('iframe')).forEach((fr, idx) => {
                try {
                    const doc = fr.contentDocument;
                    if (doc) all.push(...collectTargets(doc, 'iframe:' + idx));
                } catch(e) {}
            });
            all.sort((a,b) => (a.y - b.y) || (a.x - b.x) || (a.i - b.i));
            const picked = (typeof limit === 'number' && limit > 0) ? all.slice(-limit) : all;
            const meta = [];
            picked.forEach(item => {
                try {
                    const parent = item.img.parentNode;
                    if (!parent) return;
                    parent.removeChild(item.img);
                    meta.push({where: item.where, filename: item.filename, src: item.src});
                } catch(e) {}
            });
            try {
                document.dispatchEvent(new Event('input', {bubbles:true}));
                document.dispatchEvent(new Event('change', {bubbles:true}));
            } catch(e) {}
            return meta;
        """, int(limit) if limit else None) or []
        if removed:
            print(f"↩️ PNG/JPG로 들어간 본문 이미지 제거: {len(removed)}개")
            for m in removed[:5]:
                print("   -", {k: m.get(k) for k in ('where','filename','src')})
        return removed
    except Exception as e:
        print("PNG/JPG 본문 이미지 제거 실패:", str(e)[:120])
        return []


# 기존 삽입 함수에 1회 재시도 wrapper 적용
try:
    _orig_insert_saved_body_images_in_basic_mode_v18_retry = insert_saved_body_images_in_basic_mode

    def insert_saved_body_images_in_basic_mode(driver, image_paths):
        converted_paths = []
        for p in image_paths or []:
            wp = ensure_body_upload_path_is_webp(p)
            if wp and os.path.exists(wp):
                converted_paths.append(wp)

        if CONVERT_BODY_IMAGES_TO_WEBP:
            for p in converted_paths:
                if not str(p).lower().endswith('.webp'):
                    raise Exception(f"WebP 아닌 본문 이미지 경로 감지: {p}")

        inserted = _orig_insert_saved_body_images_in_basic_mode_v18_retry(driver, converted_paths)
        if not converted_paths or inserted < len(converted_paths):
            return inserted

        try:
            verify_tistory_recent_body_images_are_webp(driver, expected_count=len(converted_paths), strict=True)
            return inserted
        except Exception as e:
            print("⚠️ 본문 이미지 WebP 검증 실패 - 1회 자동 재시도:", str(e))
            remove_recent_non_webp_editor_images(driver, limit=len(converted_paths))
            time.sleep(0.7)

            retry_inserted = _orig_insert_saved_body_images_in_basic_mode_v18_retry(driver, converted_paths)
            if retry_inserted < len(converted_paths):
                raise Exception(f"본문 이미지 WebP 자동 재시도 실패 - 재삽입 수량 부족 ({retry_inserted}/{len(converted_paths)})")

            verify_tistory_recent_body_images_are_webp(driver, expected_count=len(converted_paths), strict=True)
            print("✅ 본문 이미지 WebP 자동 재시도 성공")
            return retry_inserted

except Exception as _e:
    print("⚠️ WebP 자동 재시도 wrapper 적용 실패:", str(_e)[:120])


if __name__ == "__main__":
    setup_daily_report_logging()
    try:
        main()
    finally:
        try:
            print("=" * 70)
            print("종료 시간:", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
            print("=" * 70)
        except Exception:
            pass
        try:
            if _REPORT_FILE_HANDLE:
                _REPORT_FILE_HANDLE.close()
        except Exception:
            pass
