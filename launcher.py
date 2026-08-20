from __future__ import annotations

import os
import socket
import subprocess
import sys
import time
from pathlib import Path

from streamlit.web import cli as stcli


APP_NAME = "Application Transfers RDA"
DEFAULT_PORT = 8502
HOST = "127.0.0.1"


def app_home() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def find_available_port(start_port: int = DEFAULT_PORT) -> int:
    for port in range(start_port, start_port + 50):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                sock.bind((HOST, port))
            except OSError:
                continue
            return port
    raise RuntimeError("No available local port found for the Streamlit app.")


def wait_for_server(port: int, timeout: float = 45.0) -> None:
    deadline = time.time() + timeout
    while time.time() < deadline:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            sock.settimeout(0.5)
            if sock.connect_ex((HOST, port)) == 0:
                return
        time.sleep(0.25)
    raise TimeoutError(f"Streamlit did not start on {HOST}:{port}.")


def streamlit_args(port: int) -> list[str]:
    base_dir = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    app_path = base_dir / "app.py"
    return [
        "streamlit",
        "run",
        str(app_path),
        "--global.developmentMode=false",
        f"--server.port={port}",
        f"--server.address={HOST}",
        "--server.headless=true",
        "--browser.gatherUsageStats=false",
    ]


def run_streamlit_server(port: int) -> None:
    sys.argv = streamlit_args(port)
    sys.exit(stcli.main())


def open_desktop_window(url: str) -> None:
    try:
        import webview
    except ImportError:
        import webbrowser

        webbrowser.open(url)
        return

    webview.create_window(APP_NAME, url, width=1200, height=850)
    webview.start()


def main() -> None:
    if "--streamlit-server" in sys.argv:
        port_arg = next((arg for arg in sys.argv if arg.startswith("--port=")), None)
        port = int(port_arg.split("=", 1)[1]) if port_arg else DEFAULT_PORT
        run_streamlit_server(port)

    os.environ.setdefault("RDA_APP_HOME", str(app_home()))
    os.environ.setdefault("RDA_DESKTOP_MODE", "1")
    port = find_available_port()
    command = [sys.executable, str(Path(__file__).resolve()), "--streamlit-server", f"--port={port}"]
    if getattr(sys, "frozen", False):
        command = [sys.executable, "--streamlit-server", f"--port={port}"]

    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    server = subprocess.Popen(
        command,
        cwd=str(app_home()),
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        creationflags=creationflags,
    )
    try:
        wait_for_server(port)
        open_desktop_window(f"http://{HOST}:{port}")
    finally:
        server.terminate()
        try:
            server.wait(timeout=5)
        except subprocess.TimeoutExpired:
            server.kill()


if __name__ == "__main__":
    main()
