"""立ち上げ時の黒い画面の表示。

Flask の app.run() は毎回、英語の「WARNING: This is a development server...」を出す。自分の PC の中だけで
使うツールには当てはまらず、利用者には不具合に見える（2026-12-20 の指摘）ので、出さない。
"""
import os
import socket
import subprocess
import sys
import time
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def _port_free(port):
    with socket.socket() as s:
        return s.connect_ex(("127.0.0.1", port)) != 0


def test_startup_prints_no_development_server_warning():
    if not _port_free(5000):
        import pytest
        pytest.skip("5000番がほかで使われている")
    env = dict(os.environ, MASK_NO_BROWSER="1", PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
    proc = subprocess.Popen([sys.executable, "app.py"], cwd=ROOT, env=env,
                            stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    try:
        status = None
        for _ in range(100):
            try:
                status = urllib.request.urlopen("http://127.0.0.1:5000/", timeout=2).status
                break
            except OSError:
                time.sleep(0.2)
        assert status == 200, "立ち上がらなかった"
    finally:
        proc.terminate()
        out = proc.communicate(timeout=20)[0].decode("utf-8", "replace")
    assert "WARNING" not in out and "development server" not in out, out
    assert "http://127.0.0.1:5000" in out          # 開く場所の案内は出る
    assert '"GET / HTTP/1.1" 200' in out            # 操作の記録の行は今までどおり出る
