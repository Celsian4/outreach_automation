"""colab_globe_ocr.sh against stand-in environments: no GPU, no network, no Paddle."""
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path

import pytest

SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "colab_globe_ocr.sh"
pytestmark = pytest.mark.skipif(sys.platform == "win32" or not shutil.which("bash"), reason="needs bash")


def _exe(path: Path, body: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("#!/usr/bin/env bash\n" + body)
    path.chmod(0o755)


@pytest.fixture
def colab(tmp_path):
    """Both environments made, but the server's packages not installed: where a failed setup
    leaves them. Like the real one, `paddleocr install_genai_server_deps` runs `paddlex` by name."""
    vp, vs, fake = tmp_path / "vp", tmp_path / "vs", tmp_path / "fake"
    _exe(vp / "bin/pip", "exit 0\n")
    _exe(vp / "bin/python", 'case "$*" in *--shard*) echo "unbuffered=${PYTHONUNBUFFERED:-}";; esac\n')
    _exe(vs / "bin/pip", "exit 0\n")
    _exe(vs / "bin/python", f'[ -f "{tmp_path}/vllm-installed" ]\n')
    _exe(vs / "bin/paddlex", f'echo "$*" >> "{tmp_path}/vllm-installed"\n')
    _exe(vs / "bin/paddleocr", f'case "$1" in\n  install_genai_server_deps) paddlex --install "genai-$2-server";;\n'
                               f'  genai_server) command -v paddlex > "{tmp_path}/server-up";;\nesac\n')
    _exe(fake / "curl", f'[ -s "{tmp_path}/server-up" ]\n')
    _exe(fake / "sleep", "exec /bin/sleep 0.05\n")
    env = {**os.environ, "PATH": f"{fake}{os.pathsep}{os.environ['PATH']}", "VP": str(vp), "VS": str(vs),
           "LOGS": str(tmp_path / "logs"), "PDFS": str(tmp_path / "pdfs"), "OUT": str(tmp_path / "out")}
    env.pop("PYTHONUNBUFFERED", None)

    def start():
        return subprocess.run(["bash", str(SCRIPT), "start", "1"], cwd=tmp_path, env=env,
                              capture_output=True, text=True, timeout=60)
    return tmp_path, start


def test_a_half_made_server_environment_is_finished(colab):
    home, start = colab
    r = start()
    assert r.returncode == 0 and "Server is up." in r.stdout, r.stdout + r.stderr
    assert (home / "vllm-installed").read_text() == "--install genai-vllm-server\n"
    start()  # installed now: not again
    assert (home / "vllm-installed").read_text() == "--install genai-vllm-server\n"


def test_the_shard_log_is_live(colab):
    home, start = colab
    start()
    log = home / "logs" / "shard-1.log"
    for _ in range(100):
        if log.exists() and log.read_text():
            break
        time.sleep(0.05)
    assert log.read_text() == "unbuffered=1\n"
