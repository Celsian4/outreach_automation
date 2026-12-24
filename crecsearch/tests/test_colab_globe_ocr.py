"""colab_globe_ocr.sh against stand-in packages: no GPU, no network, no Paddle. The environments
are real (empty) ones; `uv`, `curl` and get-pip are stand-ins that note what was asked of them."""
import os
import shutil
import signal
import subprocess
import sys
import time
from pathlib import Path

import pytest

SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "colab_globe_ocr.sh"
pytestmark = pytest.mark.skipif(sys.platform == "win32" or not shutil.which("bash"), reason="needs bash")

OCR = '''import os, sys, time
if "--watch" in sys.argv:
    print("bar", flush=True)
    time.sleep(float(os.environ.get("BAR_SECONDS", "0")))
else:
    print("unbuffered=" + os.environ.get("PYTHONUNBUFFERED", ""))
    print("a.pdf: 32/99 pages (1.0 s a page lately)")
'''
UV = '''#!{python}
import pathlib, sys
if pathlib.Path("{home}/uv-broken").exists():
    sys.exit(2)
env = pathlib.Path(sys.argv[sys.argv.index("--python") + 1]).parent.parent
with open("{home}/installs", "a") as f:
    f.write(env.name + "\\n")
site = next(env.glob("lib/python*/site-packages"))
(site / "paddleocr.py").write_text("")
(site / "pypdfium2.py").write_text("")
if any("genai-vllm-server" in a for a in sys.argv):
    (site / "vllm-0.19.0.dist-info").mkdir(exist_ok=True)
    (site / "vllm-0.19.0.dist-info" / "METADATA").write_text("Metadata-Version: 2.1\\nName: vllm\\nVersion: 0.19.0\\n")
exe = env / "bin" / "paddleocr"
exe.write_text("#!/bin/sh\\ncommand -v paddlex > {home}/server-up\\n")
exe.chmod(0o755)
(env / "bin" / "paddlex").write_text("#!/bin/sh\\n")
(env / "bin" / "paddlex").chmod(0o755)
'''
GETPIP = '''import pathlib, sys
pip = pathlib.Path(sys.prefix) / "bin" / "pip"
pip.write_text("#!/bin/sh\\\\necho pip $* >> {home}/pips\\\\n")
pip.chmod(0o755)
'''


class Colab:
    def __init__(self, home: Path):
        self.home, self.drive, self.disk = home, home / "drive", home / "content"
        self.drive.mkdir()
        (self.drive / "ocr_pdfs.py").write_text(OCR)
        fake = home / "fake"
        fake.mkdir()
        self._exe(fake / "python", f'#!/bin/sh\nexec "{sys.executable}" "$@"\n')
        self._exe(fake / "uv", UV.replace("{home}", str(home)).replace("{python}", sys.executable))
        self._exe(fake / "curl", "#!/bin/sh\ncase \"$*\" in\n  *get-pip*) printf '" + GETPIP.replace("{home}", str(home))
                  + f"';;\n  *) [ -s \"{home}/server-up\" ];;\nesac\n")
        self._exe(fake / "sleep", "#!/bin/sh\nexec /bin/sleep 0.05\n")
        self._exe(fake / "apt-get", "#!/bin/sh\nexit 1\n")
        self.env = {**os.environ, "PATH": f"{fake}{os.pathsep}{os.environ['PATH']}", "HOME": str(self.disk),
                    "VP": str(self.disk / "vp"), "VS": str(self.disk / "vs"), "LOGS": str(self.disk / "logs"),
                    "ENVS_FREE_GB": "0"}
        for name in ("PYTHONUNBUFFERED", "PADDLE_PDX_CACHE_HOME", "ENVS"):
            self.env.pop(name, None)
        self.new_runtime()

    @staticmethod
    def _exe(path, text):
        path.write_text(text)
        path.chmod(0o755)

    def new_runtime(self):
        """Colab reset: its disk is empty, Drive is as it was."""
        shutil.rmtree(self.disk, ignore_errors=True)
        self.disk.mkdir()
        (self.home / "server-up").unlink(missing_ok=True)
        (self.home / "installs").unlink(missing_ok=True)

    def models(self):
        d = self.disk / ".paddlex" / "official_models" / "PaddleOCR-VL"
        d.mkdir(parents=True)
        (d / "weights").write_text("w")

    def run(self, *args, **env):
        return subprocess.run(["bash", str(SCRIPT), *args], cwd=self.drive, env={**self.env, **env},
                              capture_output=True, text=True, timeout=60)

    def installs(self):
        f = self.home / "installs"
        return sorted(f.read_text().split()) if f.exists() else []

    def copies(self):
        return sorted(f for f in (self.drive / "envs").glob("*") if ".part" not in f.name)


def wait_for(check, seconds=20):
    end = time.time() + seconds
    while not check() and time.time() < end:
        time.sleep(0.05)
    assert check()


@pytest.fixture
def colab(tmp_path):
    return Colab(tmp_path)


def test_a_fresh_runtime_is_set_up_and_a_half_made_server_finished(colab):
    subprocess.run([sys.executable, "-m", "venv", "--without-pip", colab.env["VS"]], check=True)
    (colab.disk / "vs/bin/paddleocr").write_text("")  # what the failed install left
    r = colab.run("start", "1", ENVS="none")
    assert r.returncode == 0 and "Server is up." in r.stdout, r.stdout + r.stderr
    assert colab.installs() == ["vp", "vs"]
    assert "paddlepaddle-gpu==3.2.1" in (colab.home / "pips").read_text()
    # paddleocr runs paddlex by name
    assert (colab.home / "server-up").read_text().strip() == f"{colab.disk}/vs/bin/paddlex"
    colab.run("start", "1", ENVS="none")
    assert colab.installs() == ["vp", "vs"] and not (colab.drive / "envs").exists()


def test_the_shard_log_is_live(colab):
    colab.run("start", "1", ENVS="none")
    log = colab.disk / "logs" / "shard-1.log"
    wait_for(lambda: log.exists() and "lately" in log.read_text())
    assert log.read_text().startswith("unbuffered=1\n")


def test_pip_takes_over_when_uv_fails(colab):
    (colab.home / "uv-broken").write_text("")
    r = colab.run("start", "1", ENVS="none")
    assert "trying pip" in r.stdout
    assert "paddlex[genai-vllm-server]" in (colab.home / "pips").read_text()


def test_the_first_run_saves_the_environments_and_a_new_runtime_unpacks_them(colab):
    colab.models()
    r = colab.run("start", "1")
    assert "will be saved" in r.stdout, r.stdout + r.stderr
    wait_for(lambda: len(colab.copies()) == 3)
    colab.new_runtime()
    r = colab.run("start", "1")
    assert r.returncode == 0 and "Server is up." in r.stdout, r.stdout + r.stderr
    assert colab.installs() == [] and "will be saved" not in r.stdout
    assert (colab.disk / ".paddlex/official_models/PaddleOCR-VL/weights").read_text() == "w"


def test_a_damaged_copy_is_dropped_and_the_packages_installed(colab):
    colab.models()
    assert colab.run("start", "1").returncode == 0
    wait_for(lambda: len(colab.copies()) == 3)
    server = next(f for f in colab.copies() if f.name.startswith("server"))
    server.write_bytes(server.read_bytes()[:200])
    colab.new_runtime()
    r = colab.run("start", "1", ENVS_FREE_GB="999999")
    assert r.returncode == 0 and "can't be used" in r.stdout, r.stdout + r.stderr
    assert colab.installs() == ["vs"] and server not in colab.copies()


def test_a_copy_from_another_python_is_not_used(colab):
    colab.run("start", "1")
    wait_for(lambda: len(colab.copies()) == 2)  # no models here to save
    for f in colab.copies():
        f.rename(f.with_name(f.name.replace("-py3.", "-py2.")))
    colab.new_runtime()
    assert colab.run("start", "1", ENVS_FREE_GB="999999").returncode == 0
    assert colab.installs() == ["vp", "vs"]


def test_nothing_is_saved_when_drive_is_short_of_room(colab):
    colab.run("start", "1", ENVS="none")
    r = colab.run("save", ENVS_FREE_GB="999999")
    assert "not saving" in r.stdout and colab.copies() == []


def test_stopping_the_cell_closes_only_the_bar(colab):
    # a notebook's stop button signals the script alone, not what it started
    p = subprocess.Popen(["bash", str(SCRIPT), "start", "1"], cwd=colab.drive, text=True, stdout=subprocess.PIPE,
                         env={**colab.env, "ENVS": "none", "BAR_SECONDS": "60"})
    for line in p.stdout:
        if line.strip() == "bar":
            break
    p.send_signal(signal.SIGINT)
    assert p.wait(10) == 0 or p.returncode == 1
