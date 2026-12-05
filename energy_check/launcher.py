"""
Avvia Confronto Forniture Energia su questo PC e lo apre nel browser.
Il browser si apre solo quando il server è davvero pronto.
"""

import socket
import threading
import time
import webbrowser

from shiny import run_app

from app import app

HOST = "127.0.0.1"
FIRST_PORT = 8031


def free_port(start: int) -> int:
    """Prima porta libera a partire da start (un'app rimasta aperta tiene la sua porta)"""
    for port in range(start, start + 50):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex((HOST, port)) != 0:
                return port
    raise RuntimeError("nessuna porta libera")


def open_browser(url: str, port: int):
    for _ in range(240):  # fino a ~60 secondi
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex((HOST, port)) == 0:
                break
        time.sleep(0.25)
    webbrowser.open(url)


def main():
    port = free_port(FIRST_PORT)
    url = f"http://{HOST}:{port}"
    print(f"Confronto Forniture Energia: {url}")
    threading.Thread(target=open_browser, args=(url, port), daemon=True).start()
    run_app(app, host=HOST, port=port, reload=False, launch_browser=False)


if __name__ == "__main__":
    main()
