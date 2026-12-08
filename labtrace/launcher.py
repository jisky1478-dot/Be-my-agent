"""바로가기로 실행: 서버를 켜고(이미 켜져 있으면 그대로) 앱 창을 연다. 바탕화면·시작 메뉴 바로가기 설치.

- 자료 위치(홈) 기본값: Windows %LOCALAPPDATA%\\labtrace — OneDrive로 동기화되는 '문서' 폴더를 피한다(개인 자료가 클라우드로 올라가지 않게).
- 창: Edge/Chrome '앱 모드'(주소창 없는 창). 없으면 기본 브라우저.
- 콘솔 없이(pythonw) 실행될 때 오류는 <홈>/app.log 에 남기고 메시지 상자로 알린다.
"""
from __future__ import annotations

import base64
import json
import os
import shutil
import struct
import subprocess
import sys
import threading
import time
import traceback
import urllib.request
import zlib
from pathlib import Path

PORTS = range(8765, 8776)
APP_NAME = "labtrace 연구자료"
HOTKEY = "Ctrl+Alt+L"
_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


def default_home() -> Path:
    env = os.environ.get("LABTRACE_HOME")
    if env:
        return Path(env)
    if sys.platform.startswith("win"):
        base = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
        return Path(base) / "labtrace"
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Application Support" / "labtrace"
    return Path(os.environ.get("XDG_DATA_HOME") or Path.home() / ".local" / "share") / "labtrace"


def _make_local_server():
    from http.server import ThreadingHTTPServer
    import socket

    class LocalServer(ThreadingHTTPServer):
        """Windows에서는 SO_REUSEADDR가 '이미 쓰는 포트에 또 붙기'를 허용하므로 끄고 독점 바인드를 쓴다."""
        allow_reuse_address = not sys.platform.startswith("win")
        daemon_threads = True  # 업로드·변환 중에도 다른 요청(미리 보기·검색)을 받도록 요청마다 스레드

        def server_bind(self):
            if sys.platform.startswith("win") and hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
                self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
            super().server_bind()
    return LocalServer


LocalServer = _make_local_server()


def ping(port: int, timeout=0.6) -> dict | None:
    try:
        with _OPENER.open(f"http://127.0.0.1:{port}/api/ping", timeout=timeout) as r:
            d = json.loads(r.read().decode("utf-8"))
            return d if d.get("app") == "labtrace" else None
    except Exception:
        return None


def stop_server(port: int, wait=6.0) -> bool:
    """이 PC에서 켜져 있는 labtrace에 종료를 요청하고, 꺼질 때까지 기다린다."""
    import time
    try:
        req = urllib.request.Request(f"http://127.0.0.1:{port}/api/shutdown", data=b"", method="POST",
                                     headers={"X-Labtrace": "1"})
        _OPENER.open(req, timeout=2).read()
    except Exception:
        pass
    t0 = time.time()
    while time.time() - t0 < wait:
        if not ping(port, timeout=0.3):
            time.sleep(0.3)  # 포트가 완전히 풀릴 시간
            return True
        time.sleep(0.15)
    return False


def _browser_candidates():
    pf = [os.environ.get(k) for k in ("PROGRAMFILES(X86)", "PROGRAMFILES", "LOCALAPPDATA")]
    rel = [r"Microsoft\Edge\Application\msedge.exe", r"Google\Chrome\Application\chrome.exe"]
    for r in rel:
        for base in pf:
            if base:
                yield Path(base) / r
    for n in ("msedge", "microsoft-edge", "google-chrome", "chromium", "chromium-browser", "chrome"):
        w = shutil.which(n)
        if w:
            yield Path(w)


def open_window(url: str) -> str:
    """앱 모드 창을 연다. 반환: 사용한 방법(테스트·로그용)."""
    if os.environ.get("LABTRACE_NO_WINDOW"):
        return "none"
    for exe in _browser_candidates():
        if exe.exists():
            try:
                subprocess.Popen([str(exe), f"--app={url}", "--window-size=1440,900"])
                return f"app:{exe.name}"
            except OSError:
                continue
    import webbrowser
    webbrowser.open(url)
    return "browser"


def _notify_error(msg: str):
    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(0, msg, "labtrace", 0x10)
            return
        except Exception:
            pass
    print(msg, file=sys.stderr)


def run_app(home_path: Path, port: int | None = None, window=True) -> int:
    """빈 포트에 서버를 켠다. 같은 버전이 이미 켜져 있으면 창만 열고, 예전 버전이면 끄고 다시 켠다."""
    home_path = Path(home_path)
    home_path.mkdir(parents=True, exist_ok=True)
    if sys.stdout is None or sys.stderr is None:  # pythonw: 콘솔이 없으므로 기록 파일로
        log = open(home_path / "app.log", "a", encoding="utf-8", buffering=1)
        sys.stdout = sys.stderr = log
    try:
        ports = [port] if port else list(PORTS)
        from .web import CODE_ROOT, __version__
        from .db import Home
        from . import web
        web.H.home = Home(home_path)
        # 빠른 시작: 먼저 포트를 열어 본다. 이미 쓰이는 포트에만 '누구인지' 묻는다.
        # (Windows에서는 아무도 없는 포트에 연결을 시도하면 거절까지 약 2초씩 걸릴 수 있어, 빈 포트에는 묻지 않는다.)
        srv, used = None, None
        for p in ports:
            for attempt in range(12):
                try:
                    srv, used = LocalServer(("127.0.0.1", p), web.H), p
                    break
                except OSError:
                    pass
                info = ping(p)
                if info is None:
                    if attempt < 2:      # 방금 꺼진 서버가 포트를 놓는 중일 수 있음
                        time.sleep(0.25)
                        continue
                    break                # 다른 프로그램이 쓰는 포트 → 다음 포트
                if info.get("version") == __version__ and info.get("root") == CODE_ROOT:
                    if window:
                        open_window(f"http://127.0.0.1:{p}/")
                    print(f"이미 켜져 있음: http://127.0.0.1:{p}/")
                    return 0
                print(f"예전 labtrace(v{info.get('version')}, {info.get('root', '위치 모름')})를 끄고 v{__version__}로 다시 켭니다.")
                if not stop_server(p):
                    raise OSError(f"예전 labtrace(포트 {p})를 끄지 못했습니다. 그 창의 ⏻ 버튼으로 끄거나 PC를 다시 시작한 뒤 실행하세요.")
            if srv is not None:
                break
        if srv is None:
            raise OSError(f"사용할 수 있는 포트가 없습니다({ports[0]}~{ports[-1]}).")
        url = f"http://127.0.0.1:{used}/"
        print(f"labtrace 실행: {url}  자료 위치: {home_path}", flush=True)
        if window:
            threading.Timer(0.3, open_window, [url]).start()
        try:
            srv.serve_forever()
        except KeyboardInterrupt:
            pass
        finally:
            srv.server_close()
        return 0
    except Exception as e:
        traceback.print_exc()
        _notify_error(f"labtrace를 시작하지 못했습니다.\n\n{type(e).__name__}: {e}\n\n자세한 기록: {home_path / 'app.log'}")
        return 1


# ------------------------------------------------------------------ 아이콘 · 바로가기

def make_icon(path: Path, size: int = 64) -> Path:
    """표준 라이브러리만으로 ICO(내부 PNG) 생성: 진녹색 둥근 사각형 + 흰 돋보기."""
    import math
    px = bytearray()
    r_box = size * 0.22
    cx = cy = size * 0.44
    for y in range(size):
        px.append(0)
        for x in range(size):
            # 둥근 사각형 마스크
            dx = max(r_box - x, 0, x - (size - 1 - r_box))
            dy = max(r_box - y, 0, y - (size - 1 - r_box))
            inside = dx * dx + dy * dy <= r_box * r_box
            if not inside:
                px += b"\x00\x00\x00\x00"
                continue
            d = math.hypot(x - cx, y - cy)
            ring = abs(d - size * 0.22) <= size * 0.05
            hx, hy = x - cx, y - cy
            t = (hx + hy) / 2
            handle = size * 0.17 < t < size * 0.42 and abs(hx - hy) <= size * 0.075 * 1.4
            px += b"\xff\xff\xff\xff" if (ring or handle) else bytes((15, 94, 87, 255))
    def chunk(tag, data):
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)
    png = (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", size, size, 8, 6, 0, 0, 0))
           + chunk(b"IDAT", zlib.compress(bytes(px), 9)) + chunk(b"IEND", b""))
    ico = struct.pack("<HHH", 0, 1, 1) + struct.pack("<BBBBHHII", size % 256, size % 256, 0, 0, 1, 32, len(png), 22) + png
    path.write_bytes(ico)
    return path


def _ps_quote(s: str) -> str:
    return "'" + str(s).replace("'", "''") + "'"


def shortcut_script(target: str, args: str, workdir: str, icon: str, name: str = APP_NAME, hotkey: str = HOTKEY) -> str:
    return "\n".join([
        "$ws = New-Object -ComObject WScript.Shell",
        "$made = @()",
        "foreach ($pair in @(@([Environment]::GetFolderPath('Desktop'), $true), @([Environment]::GetFolderPath('Programs'), $false))) {",
        f"  $lnk = Join-Path $pair[0] ({_ps_quote(name)} + '.lnk')",
        "  $s = $ws.CreateShortcut($lnk)",
        f"  $s.TargetPath = {_ps_quote(target)}",
        f"  $s.Arguments = {_ps_quote(args)}",
        f"  $s.WorkingDirectory = {_ps_quote(workdir)}",
        f"  $s.IconLocation = {_ps_quote(icon)}",
        "  $s.Description = 'labtrace: 연구 자료 찾기 · 고칠 곳 찾기 · 즉시 정리 (이 PC 안에서만)'",
        f"  if ($pair[1]) {{ $s.Hotkey = {_ps_quote(hotkey)} }}",
        "  $s.Save()",
        "  $made += $lnk",
        "}",
        "$made -join \"`n\"",
    ])


def install_shortcuts(home_path: Path, custom_home: bool) -> list[str]:
    if not sys.platform.startswith("win"):
        raise OSError("바로가기 설치는 Windows에서만 지원합니다. macOS/Linux에서는 run_labtrace.sh를 사용하세요.")
    home_path.mkdir(parents=True, exist_ok=True)
    icon = make_icon(home_path / "labtrace.ico")
    exe = Path(sys.executable)
    pyw = exe.with_name("pythonw.exe")
    target = str(pyw if pyw.exists() else exe)
    workdir = str(Path(__file__).resolve().parent.parent)
    args = "-m labtrace" + (f' --home "{home_path}"' if custom_home else "") + " app"
    script = shortcut_script(target, args, workdir, str(icon))
    enc = base64.b64encode(script.encode("utf-16-le")).decode()
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-EncodedCommand", enc],
                       capture_output=True, text=True, timeout=60)
    if r.returncode != 0:
        raise OSError(f"바로가기를 만들지 못했습니다: {r.stderr.strip()[:400]}")
    return [ln for ln in r.stdout.splitlines() if ln.strip()]


def launch_detached(home_path: Path, custom_home: bool):
    exe = Path(sys.executable)
    pyw = exe.with_name("pythonw.exe")
    cmd = [str(pyw if pyw.exists() else exe), "-m", "labtrace"] + (["--home", str(home_path)] if custom_home else []) + ["app"]
    flags = 0x00000008 | 0x00000200 if sys.platform.startswith("win") else 0  # DETACHED_PROCESS | NEW_PROCESS_GROUP
    subprocess.Popen(cmd, cwd=str(Path(__file__).resolve().parent.parent), creationflags=flags,
                     stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
