"""Checks on the deployment files (Dockerfile, Compose, Caddy, scripts); no Docker needed."""
import re
import shlex
import shutil
import subprocess
from pathlib import Path

import pytest

from webapp.app import FORM_OVERHEAD, SETTING_MAX, TRUSTED_PROXIES_ENV

ROOT = Path(__file__).resolve().parents[2]
DEPLOY = ROOT / "deploy"
MiB = 1 << 20


def _text(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def _block(text: str, header: str, indent: int) -> str:
    """Lines under ``header`` (at ``indent`` spaces) up to the next line at that indent."""
    lines = text.splitlines()
    start = lines.index(" " * indent + header)
    out = []
    for line in lines[start + 1:]:
        stripped = line.lstrip(" ")
        if stripped and not stripped.startswith("#") and len(line) - len(stripped) <= indent:
            break
        out.append(line)
    return "\n".join(out)


def _list_items(block: str, key: str) -> list[str]:
    """The ``- item`` entries under ``key:`` inside a service block."""
    inner = _block(block, key + ":", 4)
    return [ln.strip()[2:].strip().strip('"') for ln in inner.splitlines()
            if ln.strip().startswith("- ")]


def _compose() -> str:
    return _text(DEPLOY / "docker-compose.yml")


def _app() -> str:
    return _block(_compose(), "app:", 2)


def _caddy_service() -> str:
    return _block(_compose(), "caddy:", 2)


def _cmd() -> list[str]:
    import json
    line = [ln for ln in _text(ROOT / "Dockerfile").splitlines() if ln.startswith("CMD ")][-1]
    return json.loads(line[4:])


def test_compose_runs_app_as_non_root():
    users = [ln.split()[1] for ln in _text(ROOT / "Dockerfile").splitlines()
             if ln.startswith("USER ")]
    assert users and users[-1] not in ("root", "0", "0:0")
    app = _app()
    assert re.search(r"^\s+read_only: true$", app, re.M)
    assert "user:" not in app  # the image's non-root USER is not overridden
    targets = [re.search(r":(/[^:]*)(:r[ow])?$", item).group(1)
               for item in _list_items(app, "volumes")]
    # the site data, and the Record index folder again as a separate read-only bind
    assert targets == ["/data", "/data/record"]
    record_mount = _list_items(app, "volumes")[1]
    assert record_mount.endswith(":/data/record:ro")
    tmpfs = _list_items(app, "tmpfs")
    assert len(tmpfs) == 1 and tmpfs[0].split(":")[0] == "/tmp"
    assert re.search(r"^\s+- ALL$", _block(app, "cap_drop:", 4), re.M)
    assert "no-new-privileges:true" in app
    assert "ports:" not in app  # only Caddy is reachable from outside


def test_app_runs_one_worker_and_ignores_uvicorn_proxy_headers():
    cmd = _cmd()
    assert cmd[:2] == ["uvicorn", "--factory"]
    assert "webapp.asgi:create_app_from_env" in cmd
    assert cmd[cmd.index("--workers") + 1] == "1"
    assert "--no-proxy-headers" in cmd and "--proxy-headers" not in cmd


def test_trusted_proxy_is_exactly_caddy():
    m = re.search(r"ipv4_address: ([\d.]+)", _caddy_service())
    assert m
    trusted = re.search(rf"{TRUSTED_PROXIES_ENV}: \"?([^\"\n]+)", _app())
    assert trusted and trusted.group(1).strip() == m.group(1) + "/32"


def test_env_example_has_no_real_secret():
    example = _text(DEPLOY / ".env.example")
    values = dict(ln.split("=", 1) for ln in example.splitlines()
                  if ln.strip() and not ln.startswith("#"))
    assert set(values) >= {"TEMPLATEMERGE_SECRET", "TEMPLATEMERGE_DOMAIN"}
    assert values["TEMPLATEMERGE_SECRET"] == ""  # setup.sh writes the real one on the server
    assert not (DEPLOY / ".env").exists()
    assert ".env" in _text(ROOT / ".gitignore").split()
    assert "TEMPLATEMERGE_SECRET=" not in _compose()  # only ${...} references


def test_caddy_redirects_http_and_proxies_app():
    caddy = _text(DEPLOY / "Caddyfile")
    code = "\n".join(ln.split("#", 1)[0] for ln in caddy.splitlines())
    # A bare domain as the site address gives automatic HTTPS and the HTTP->HTTPS redirect;
    # nothing may switch either off.
    assert re.search(r"^\{\$TEMPLATEMERGE_DOMAIN\} \{$", code, re.M)
    assert "auto_https" not in code and "http://" not in code
    assert re.search(r"^\s+reverse_proxy app:8000$", code, re.M)
    assert "Strict-Transport-Security" not in code  # the app sends HSTS itself
    ports = _list_items(_caddy_service(), "ports")
    # IPv4 only: IPv6 would arrive through docker-proxy, all from one address (one rate limit).
    assert sorted(ports) == ["0.0.0.0:443:443", "0.0.0.0:443:443/udp", "0.0.0.0:80:80"]


def test_caddy_body_limit_matches_app_cap():
    m = re.search(r"max_size (\d+)MiB", _text(DEPLOY / "Caddyfile"))
    assert m
    assert int(m.group(1)) * MiB == SETTING_MAX["max_batch_mb"] * MiB + FORM_OVERHEAD


def test_requirements_lock_pins_exact_versions():
    lines = [ln.strip() for ln in _text(DEPLOY / "requirements.lock").splitlines()
             if ln.strip() and not ln.startswith("#")]
    assert all(re.fullmatch(r"[A-Za-z0-9_.-]+==[A-Za-z0-9.+]+", ln) for ln in lines), lines
    names = {ln.split("==")[0].lower().replace("_", "-") for ln in lines}
    assert {"fastapi", "jinja2", "uvicorn", "python-multipart", "argon2-cffi", "pyotp",
            "extract-msg", "msgforge", "openpyxl"} <= names
    assert "templatemerge" not in names and "pywin32" not in names


def _lock_names() -> set[str]:
    return {ln.split("==")[0].strip().lower().replace("_", "-")
            for ln in _text(DEPLOY / "requirements.lock").splitlines()
            if ln.strip() and not ln.startswith("#")}


def test_requirements_lock_pins_every_requirement_of_the_three_packages():
    # A requirement missing here is installed at whatever version is newest on the day the
    # image is built, never the one the tests ran with (truststore was, until 2026-12-23).
    tomllib = pytest.importorskip("tomllib")  # Python 3.11+
    wanted = []
    for folder, extras in (("templatemerge", ["files"]), ("crecsearch", []), ("webapp", [])):
        project = tomllib.loads(_text(ROOT / folder / "pyproject.toml"))["project"]
        wanted += project["dependencies"]
        for extra in extras:
            wanted += project["optional-dependencies"][extra]
    names = {re.split(r"[\s<>=!~\[;]", item, maxsplit=1)[0].lower().replace("_", "-") for item in wanted}
    names -= {"templatemerge", "crecsearch", "pywin32"}  # the folders themselves; Windows only
    assert names - _lock_names() == set()


def test_image_installs_the_packages_against_the_pinned_versions():
    dockerfile = _text(ROOT / "Dockerfile")
    install = re.search(r'RUN pip install [^\n]*"\./templatemerge\[files\]"[^\n]*', dockerfile).group(0)
    # -c: a requirement the lock pins can only be installed at that version
    assert "-c requirements.lock" in install and "-c requirements-search.txt" in install
    assert "--no-deps" not in _text(DEPLOY / "requirements.lock")  # the header says what is done


@pytest.mark.skipif(shutil.which("bash") is None, reason="needs bash")
@pytest.mark.parametrize("script", ["setup.sh", "update.sh"])
def test_scripts_parse(script):
    path = DEPLOY / script
    assert subprocess.run(["bash", "-n", str(path)]).returncode == 0
    assert _text(path).startswith("#!/usr/bin/env bash\nset -euo pipefail")


def test_setup_script_does_the_brief():
    setup = _text(DEPLOY / "setup.sh")
    for needle in ("unattended-upgrades", "docker-compose-plugin", "ufw default deny incoming",
                   "ufw allow 22/tcp", "ufw allow 80/tcp", "ufw allow 443",
                   "chmod 600", "TEMPLATEMERGE_SECRET=", "up -d", "add-user",
                   "templatemerge-cleanup.timer"):
        assert needle in setup, needle
    allowed = re.findall(r"ufw allow (\S+)", setup)
    assert sorted(allowed) == ["22/tcp", "443", "80/tcp"]


def test_cleanup_timer_runs_hourly_inside_the_app():
    timer = _text(DEPLOY / "templatemerge-cleanup.timer")
    assert "OnCalendar=hourly" in timer
    service = _text(DEPLOY / "templatemerge-cleanup.service")
    exec_line = [ln for ln in service.splitlines() if ln.startswith("ExecStart=")][0]
    args = shlex.split(exec_line[len("ExecStart="):])
    assert args[1:] == ["exec", "-T", "app", "python", "-m", "webapp.cli", "cleanup"]


def test_logs_go_to_journald_kept_14_days():
    compose = _compose()
    assert "json-file" not in compose
    for service in (_app(), _caddy_service()):
        assert re.search(r"^\s+logging: \*?\S*", service, re.M)
    assert re.search(r"^\s+driver: journald$", compose, re.M)
    setup = _text(DEPLOY / "setup.sh")
    assert "/etc/systemd/journald.conf.d/" in setup
    assert "MaxRetentionSec=14day" in setup
    assert "systemctl restart systemd-journald" in setup


def test_setup_upgrades_without_config_prompts():
    setup = _text(DEPLOY / "setup.sh")
    assert "export DEBIAN_FRONTEND=noninteractive" in setup
    opts = re.search(r"^APT_OPTS=\((.*)\)$", setup, re.M)
    assert opts and "--force-confdef" in opts.group(1) and "--force-confold" in opts.group(1)
    lines = re.findall(r"^\s*apt-get .*\b(?:upgrade|install)\b.*$", setup, re.M)
    assert len(lines) == 3
    for line in lines:
        assert line.strip().startswith('apt-get "${APT_OPTS[@]}" '), line


def test_setup_refuses_to_overwrite_installed_code_from_another_folder():
    setup = _text(DEPLOY / "setup.sh")
    guard = setup.index('if [[ "$SRC" != "$BASE/src" && -e "$BASE/src" ]]')
    assert guard < setup.index("rsync ")
    assert "exit 1" in setup[guard:setup.index("rsync ")]
    assert "sudo bash /opt/templatemerge/src/deploy/setup.sh" in _text(ROOT / "docs/web-setup.md")


def test_docs_copy_only_tracked_files():
    doc = _text(ROOT / "docs/web-setup.md")
    assert "scp -r" not in doc
    assert "git archive" in doc


# --- final review -----------------------------------------------------------------------

TZ_DEFAULT = "America/New_York"


def test_time_zone_is_configurable_and_reaches_the_app():
    example = _text(DEPLOY / ".env.example")
    values = dict(ln.split("=", 1) for ln in example.splitlines()
                  if ln.strip() and not ln.startswith("#"))
    assert values["TEMPLATEMERGE_TZ"] == TZ_DEFAULT
    assert re.search(r"^\s+TZ: \"?\$\{TEMPLATEMERGE_TZ:-America/New_York\}\"?$", _app(), re.M)
    setup = _text(DEPLOY / "setup.sh")
    assert f"TZ_DEFAULT={TZ_DEFAULT}\n" in setup
    assert "TEMPLATEMERGE_TZ=%s" in setup and '"$TZ_DEFAULT" > "$BASE/.env"' in setup  # new .env
    # a re-run adds the line to an older .env that lacks it, and never changes a chosen zone
    assert re.search(r"grep -q '\^TEMPLATEMERGE_TZ=' \"\$BASE/.env\" \|\|", setup)
    # the slim image has no zone files; without them TZ is silently ignored (UTC)
    assert re.search(r"apt-get install [^\n]*\btzdata\b", _text(ROOT / "Dockerfile"))
    assert "TEMPLATEMERGE_TZ" in _text(ROOT / "docs/web-setup.md")


def test_setup_creates_account_without_piping_the_password_prompt():
    setup = _text(DEPLOY / "setup.sh")
    lines = [ln for ln in setup.splitlines() if "webapp.cli add-user" in ln and "COMPOSE" in ln
             and not ln.lstrip().startswith(("#", "echo"))]
    assert len(lines) == 1, lines
    line = lines[0]
    assert "|" not in line and "$(" not in line and ">" not in line  # stdout stays the terminal
    assert " -T " not in line  # a TTY, so getpass doesn't echo the password
    assert "--uri-file /data/" in line
    m = re.search(r"--uri-file /data/(\S+)", line)
    host_file = f"$BASE/data/{m.group(1)}"
    after = setup[setup.index(line):]
    assert f'qrencode -t ANSIUTF8 "$uri"' in after
    assert f'rm -f "{host_file}"' in setup or 'rm -f "$uri_file"' in setup
    assert "tee" not in setup


# --- Record search deployment (Task 11) ---------------------------------------------------

def _indexer() -> str:
    return _block(_compose(), "indexer:", 2)


def test_indexer_service_runs_the_nightly_update_without_ports():
    indexer = _indexer()
    assert "ports:" not in indexer
    assert re.search(r"^\s+restart: \"no\"$", indexer, re.M)
    assert re.search(r'^\s+profiles: \["indexer"\]$', indexer, re.M)
    assert "image: templatemerge-web:local" in indexer
    assert re.search(r"command: \[?.*python.*-m.*crecsearch.*update.*--home.*/data/record/current",
                     indexer)
    assert re.search(r"^\s+cpus: \"?\$\{CRECSEARCH_CPUS:-1\}\"?$", indexer, re.M)
    assert re.search(r"^\s+mem_limit: 2g$", indexer, re.M)
    # the key comes from the server's .env by reference; the compose file holds no value
    assert re.search(r"^\s+GOVINFO_API_KEY: \$\{GOVINFO_API_KEY:-\}$", indexer, re.M)
    # the index folder is read-write for the indexer only
    mounts = _list_items(indexer, "volumes")
    assert len(mounts) == 1 and mounts[0].endswith(":/data/record")
    assert re.search(r"^\s+read_only: true$", indexer, re.M)
    assert re.search(r"^\s+- ALL$", _block(indexer, "cap_drop:", 4), re.M)
    assert "no-new-privileges:true" in indexer
    assert "user:" not in indexer


def test_env_example_has_an_empty_govinfo_key():
    example = _text(DEPLOY / ".env.example")
    values = dict(ln.split("=", 1) for ln in example.splitlines()
                  if ln.strip() and not ln.startswith("#"))
    assert values["GOVINFO_API_KEY"] == ""
    assert "GOVINFO_API_KEY=" not in _compose()


def test_dockerfile_installs_cpu_torch_then_search_extra_and_bakes_the_model():
    from crecsearch.config import DEFAULTS
    dockerfile = _text(ROOT / "Dockerfile")
    cpu = dockerfile.index("https://download.pytorch.org/whl/cpu")
    assert cpu < dockerfile.index('"./crecsearch[embed]"')
    assert re.search(r"^ARG MODEL_ID=" + re.escape(DEFAULTS["model"]) + "$", dockerfile, re.M)
    assert DEFAULTS["model"] == "google/embeddinggemma-2"
    assert re.search(r"^ARG MODEL_REVISION=" + re.escape(DEFAULTS["model_revision"]) + "$",
                     dockerfile, re.M)
    assert '--revision "$MODEL_REVISION"' in dockerfile
    assert "HF_HOME=/srv/models" in dockerfile
    assert dockerfile.index("fetch-model.py") < dockerfile.index("HF_HUB_OFFLINE=1")
    assert dockerfile.index("USER app") > dockerfile.index("fetch-model.py")


def test_search_requirements_pin_the_embedding_library():
    # I4: the Mac's document vectors and the server's query vectors come from the same code
    text = _text(DEPLOY / "requirements-search.txt")
    code = [ln.strip() for ln in text.splitlines() if ln.strip() and not ln.startswith("#")]
    assert [ln.split("==")[0] for ln in code] == ["sentence-transformers", "transformers", "pillow", "torchvision"]
    assert all(re.fullmatch(r"[a-z-]+==[\d.]+", ln) for ln in code), code
    pyproject = _text(ROOT / "crecsearch/pyproject.toml")
    for ln in code:  # the Mac's "./crecsearch[embed]" installs the same versions
        assert f'"{ln}"' in pyproject, ln
    lock = _text(DEPLOY / "requirements.lock")
    assert re.search(r"^numpy==[\d.]+$", lock, re.M) and re.search(r"^httpx==[\d.]+$", lock, re.M)
    pins = [ln for ln in lock.splitlines() if ln and not ln.startswith("#")]
    assert not [ln for ln in pins if ln.startswith(("torch", "sentence"))]


def test_update_timer_is_nightly_and_persistent():
    timer = _text(DEPLOY / "crecsearch-update.timer")
    assert re.search(r"^OnCalendar=\*-\*-\* 03:00$", timer, re.M)
    assert "Persistent=true" in timer
    service = _text(DEPLOY / "crecsearch-update.service")
    exec_line = [ln for ln in service.splitlines() if ln.startswith("ExecStart=")][0]
    args = shlex.split(exec_line[len("ExecStart="):])
    # the host lock the swap wrapper also takes (a swap never lands mid-update)
    assert args[:2] == ["/usr/bin/flock", "/run/crecsearch.lock"]
    assert args[2] == "/opt/templatemerge/compose.sh"
    assert args[3:] == ["run", "--rm", "--no-deps", "-T", "indexer"]
    assert "Type=oneshot" in service


@pytest.mark.parametrize("script", ["setup.sh", "update.sh"])
def test_scripts_install_the_update_timer_from_the_update_hour_setting(script):
    text = _text(DEPLOY / script)
    assert "install-search-timer.sh" in text
    helper = _text(DEPLOY / "install-search-timer.sh")
    assert "update_hour" in helper and "crecsearch-update.timer" in helper
    assert "systemctl enable --now crecsearch-update.timer" in helper
    assert "|| hour=3" in helper  # default when the site isn't up


def test_setup_asks_for_the_key_once_and_writes_it_to_env():
    setup = _text(DEPLOY / "setup.sh")
    assert "ask-govinfo-key.sh" in setup and "ask-govinfo-key.sh" in _text(DEPLOY / "update.sh")
    ask = _text(DEPLOY / "ask-govinfo-key.sh")
    assert "read -r -s" in ask  # nothing echoed
    assert "grep -q '^GOVINFO_API_KEY=.'" in ask  # asked only if .env has none
    assert subprocess.run(["bash", "-n", str(DEPLOY / "ask-govinfo-key.sh")]).returncode == 0
    assert "crecsearch-swap-in" in setup and "/usr/local/bin/crecsearch-swap-in" in setup
    wrapper = _text(DEPLOY / "crecsearch-swap-in")
    assert wrapper.startswith("#!/usr/bin/env bash\nset -euo pipefail")
    assert "run --rm --no-deps -T indexer python -m crecsearch swap-in" in wrapper
    assert subprocess.run(["bash", "-n", str(DEPLOY / "crecsearch-swap-in")]).returncode == 0
    assert subprocess.run(["bash", "-n", str(DEPLOY / "install-search-timer.sh")]).returncode == 0


def test_docs_cover_sync_setup_and_the_mac_guide():
    web = _text(ROOT / "docs/web-setup.md")
    for needle in ("NOPASSWD: /usr/local/bin/crecsearch-swap-in", "df -h", "GOVINFO_API_KEY",
                   "crecsearch sync"):
        assert needle in web, needle
    guide = _text(ROOT / "crecsearch/README.md")
    for needle in ("crecsearch index", "crecsearch pause", "crecsearch status", "crecsearch sync",
                   "crecsearch sources add", "crecsearch sources remove", "crecsearch config",
                   "GOVINFO_API_KEY", "Another crecsearch process is writing", "is damaged"):
        assert needle in guide, needle


# --- Task 11 fix round 1 ------------------------------------------------------------------

import os  # noqa: E402
import stat  # noqa: E402
import sys  # noqa: E402

needs_bash = pytest.mark.skipif(shutil.which("bash") is None, reason="needs bash")


def _stub(path: Path, body: str) -> Path:
    path.write_text("#!/usr/bin/env bash\n" + body)
    path.chmod(0o755)
    return path


def _copy_script(name: str, tmp_path: Path, replace: dict[str, str]) -> Path:
    """deploy/NAME with its fixed paths pointed into tmp_path (each line must exist)."""
    text = _text(DEPLOY / name)
    for old, new in replace.items():
        assert old in text, old
        text = text.replace(old, new)
    out = tmp_path / name
    out.write_text(text)
    return out


# I1: the model download never stops the website build; an optional token is a build secret.

def test_dockerfile_downloads_the_model_with_a_build_secret_and_a_warning():
    dockerfile = _text(ROOT / "Dockerfile")
    assert dockerfile.startswith("# syntax=docker/dockerfile:1")
    run = [ln for ln in dockerfile.splitlines() if "fetch-model.py" in ln and ln.startswith("RUN")]
    assert len(run) == 1
    assert "--mount=type=secret,id=hf_token" in run[0] and "required=false" in run[0]
    assert '"$MODEL_ID"' in run[0]
    # never a build argument or an ENV: those end up in the image
    assert not re.search(r"^(ARG|ENV)\b.*(HF_TOKEN|hf_token|TOKEN)", dockerfile, re.M)
    assert "SentenceTransformer(sys.argv[1])" not in dockerfile  # the bare download is gone
    assert dockerfile.index("fetch-model.py") < dockerfile.index("HF_HUB_OFFLINE=1")


def test_compose_passes_the_token_file_only_as_a_build_secret():
    app = _app()
    build = _block(app, "build:", 4)
    assert re.search(r"^\s+secrets:\n\s+- hf_token$", build, re.M), build
    secrets = _block(_compose(), "secrets:", 0)
    assert re.search(r"^  hf_token:\n    file: \$\{TEMPLATEMERGE_HF_TOKEN_FILE:-/dev/null\}$",
                     secrets, re.M), secrets
    assert "HF_TOKEN" not in app.replace("TEMPLATEMERGE_HF_TOKEN_FILE", "")
    assert "HF_TOKEN" not in _indexer()


def _fake_st_dir(tmp_path: Path, behaviour: str) -> Path:
    mods = tmp_path / "mods"
    mods.mkdir()
    (mods / "sentence_transformers.py").write_text(
        "import os\n"
        "class SentenceTransformer:\n"
        "    def __init__(self, model_id, token=None, **kw):\n"
        "        open(os.environ['ST_LOG'], 'w').write(repr((model_id, token)))\n"
        + behaviour)
    return mods


def _fetch(tmp_path: Path, mods: Path, token: str | None):
    token_file = tmp_path / "hf_token"
    if token is not None:
        token_file.write_text(token + "\n")
    env = dict(os.environ, PYTHONPATH=str(mods), ST_LOG=str(tmp_path / "st.log"),
               HF_HOME=str(tmp_path / "models"))
    return subprocess.run([sys.executable, str(DEPLOY / "fetch-model.py"), "org/some-model",
                           "--token-file", str(token_file)],
                          capture_output=True, text=True, env=env)


def test_fetch_model_failure_warns_once_and_lets_the_build_go_on(tmp_path):
    secret = "hf_SECRETtoken123"
    mods = _fake_st_dir(tmp_path, f"        raise OSError('401 gated repo; token {secret} refused')\n")
    (tmp_path / "models/hub/models--org--some-model").mkdir(parents=True)  # a partial download
    r = _fetch(tmp_path, mods, secret)
    assert r.returncode == 0
    assert r.stdout == ""
    lines = [ln for ln in r.stderr.splitlines() if ln.strip()]
    assert len(lines) == 1, r.stderr
    line = lines[0]
    assert line.startswith("WARNING")
    for needle in ("MODEL_ID=org/some-model", "crecsearch/config.py", "Search model not installed",
                   "HF_TOKEN", "/opt/templatemerge/.env"):
        assert needle in line, needle
    assert secret not in r.stderr
    assert eval((tmp_path / "st.log").read_text()) == ("org/some-model", secret)
    # nothing half-downloaded stays behind to look like an installed model
    assert not (tmp_path / "models/hub/models--org--some-model").exists()


def test_fetch_model_downloads_the_pinned_revision(tmp_path):
    mods = tmp_path / "mods_rev"
    mods.mkdir()
    (mods / "sentence_transformers.py").write_text(
        "import os\n"
        "class SentenceTransformer:\n"
        "    def __init__(self, model_id, token=None, revision=None, **kw):\n"
        "        open(os.environ['ST_LOG'], 'w').write(repr((model_id, revision)))\n")
    env = dict(os.environ, PYTHONPATH=str(mods), ST_LOG=str(tmp_path / "st.log"),
               HF_HOME=str(tmp_path / "models"))
    for extra, want in ((["--revision", "0123abc"], "0123abc"), (["--revision", ""], None), ([], None)):
        r = subprocess.run([sys.executable, str(DEPLOY / "fetch-model.py"), "org/m",
                            "--token-file", str(tmp_path / "none"), *extra],
                           capture_output=True, text=True, env=env)
        assert r.returncode == 0 and "WARNING" not in r.stderr, r.stderr
        assert eval((tmp_path / "st.log").read_text()) == ("org/m", want)


def test_fetch_model_success_is_quiet_and_works_without_a_token(tmp_path):
    mods = _fake_st_dir(tmp_path, "        pass\n")
    r = _fetch(tmp_path, mods, None)
    assert r.returncode == 0 and "WARNING" not in r.stderr
    assert eval((tmp_path / "st.log").read_text()) == ("org/some-model", None)
    r = _fetch(tmp_path, mods, "")  # empty secret file (no HF_TOKEN in .env) = no token
    assert eval((tmp_path / "st.log").read_text()) == ("org/some-model", None)


@needs_bash
def test_build_image_hands_the_token_to_compose_as_a_temporary_root_only_file(tmp_path):
    secret = "hf_SECRETtoken123"
    base = tmp_path / "base"
    base.mkdir()
    (base / ".env").write_text(f"TEMPLATEMERGE_SECRET=x\nHF_TOKEN={secret}\n")
    log = tmp_path / "compose.log"
    _stub(base / "compose.sh",
          f'f=$TEMPLATEMERGE_HF_TOKEN_FILE\n'
          f'echo "args=$*" > {log}\n'
          f'echo "content=$(cat "$f")" >> {log}\n'
          f'echo "mode=$(stat -c %a "$f" 2>/dev/null || stat -f %Lp "$f")" >> {log}\n'
          f'echo "file=$f" >> {log}\n')
    script = _copy_script("build-image.sh", tmp_path, {"BASE=/opt/templatemerge": f"BASE={base}"})
    r = subprocess.run(["bash", str(script)], capture_output=True, text=True)
    assert r.returncode == 0, r.stderr
    assert secret not in r.stdout + r.stderr
    got = dict(ln.split("=", 1) for ln in log.read_text().splitlines())
    assert got["args"] == "build --pull"
    assert got["content"] == secret and got["mode"] == "600"
    assert not Path(got["file"]).exists()  # removed after the build
    # no HF_TOKEN line: an empty secret file, still removed
    (base / ".env").write_text("TEMPLATEMERGE_SECRET=x\n")
    assert subprocess.run(["bash", str(script)], capture_output=True).returncode == 0
    got = dict(ln.split("=", 1) for ln in log.read_text().splitlines())
    assert got["content"] == "" and not Path(got["file"]).exists()


@pytest.mark.parametrize("script", ["setup.sh", "update.sh"])
def test_setup_and_update_build_through_build_image(script):
    text = _text(DEPLOY / script)
    assert "deploy/build-image.sh" in text
    assert not re.search(r'"\$COMPOSE" build', text)


def test_docs_explain_the_model_token_and_the_missing_model_message():
    guide = _text(ROOT / "crecsearch/README.md")
    for needle in ("HF_TOKEN", "/opt/templatemerge/.env", "Search model not installed",
                   "crecsearch/config.py", "MODEL_ID"):
        assert needle in guide, needle
    assert "HF_TOKEN" in _text(DEPLOY / ".env.example")
    assert "Search model not installed" in _text(ROOT / "docs/web-setup.md")


# I2, M2, M6: the swap wrapper.

def _wrapper(tmp_path: Path, compose_exit: int = 0):
    base = tmp_path / "base"
    record = base / "data" / "record"
    (record / "incoming-1").mkdir(parents=True)
    (record / "incoming-1" / "record.db").write_text("")
    log = tmp_path / "calls.log"
    _stub(base / "compose.sh", f'echo "compose $*" >> {log}\nexit {compose_exit}\n')
    bindir = tmp_path / "bin"
    bindir.mkdir()
    _stub(bindir / "chown", f'echo "chown $*" >> {log}\n')
    script = _copy_script("crecsearch-swap-in", tmp_path, {
        "BASE=/opt/templatemerge": f"BASE={base}",
        "LOCK=/run/crecsearch.lock": f"LOCK={tmp_path}/crecsearch.lock",
        '[[ $EUID -eq 0 ]] || exec sudo "$0" "$@"': ":",
    })

    def run(*args):
        env = dict(os.environ, PATH=f"{bindir}:{os.environ['PATH']}")
        r = subprocess.run(["bash", str(script), *args], capture_output=True, text=True, env=env)
        calls = log.read_text().splitlines() if log.exists() else []
        log.unlink(missing_ok=True)
        return r, calls

    return record, run


@needs_bash
def test_swap_wrapper_swaps_then_gives_the_new_index_to_the_app_user(tmp_path):
    record, run = _wrapper(tmp_path)
    (record / "current").mkdir()  # as the (stubbed) swap leaves it
    r, calls = run("--incoming", f"{record}/incoming-1", "--current", f"{record}/current")
    assert r.returncode == 0, r.stderr
    assert calls == [
        "compose run --rm --no-deps -T indexer python -m crecsearch swap-in "
        "--incoming /data/record/incoming-1 --current /data/record/current --drop-old",
        f"chown -R -h -P 10001 {record}/current",  # owner only: the group keeps sync's hard links
    ]


@needs_bash
def test_swap_wrapper_refuses_a_copy_holding_symlinks(tmp_path):
    # M1: nothing in a copied index is a link; one planted there is never swapped in or chowned
    record, run = _wrapper(tmp_path)
    (record / "incoming-1" / "vectors").mkdir()
    (record / "incoming-1" / "vectors" / "x.npy").symlink_to("/etc/shadow")
    r, calls = run("--incoming", f"{record}/incoming-1", "--current", f"{record}/current")
    assert r.returncode == 2 and calls == []
    assert "symbolic link" in r.stderr


@needs_bash
def test_swap_wrapper_never_chowns_a_current_that_is_a_symlink(tmp_path):
    record, run = _wrapper(tmp_path)
    (tmp_path / "elsewhere").mkdir()
    (record / "current").symlink_to(tmp_path / "elsewhere")  # as if swapped to a link
    r, calls = run("--incoming", f"{record}/incoming-1", "--current", f"{record}/current")
    assert r.returncode != 0
    assert not [c for c in calls if c.startswith("chown")]


@needs_bash
def test_failed_swap_leaves_the_copy_owned_by_the_ssh_user_for_a_retry(tmp_path):
    record, run = _wrapper(tmp_path, compose_exit=1)
    r, calls = run("--incoming", f"{record}/incoming-1", "--current", f"{record}/current")
    assert r.returncode != 0
    assert calls[0].startswith("compose run")
    assert not [c for c in calls if c.startswith("chown")]  # rsync can still write the copy


@needs_bash
@pytest.mark.skipif(shutil.which("flock") is None, reason="needs flock")
def test_swap_wrapper_refuses_while_the_nightly_update_holds_the_lock(tmp_path):
    record, run = _wrapper(tmp_path)
    holder = subprocess.Popen(["flock", str(tmp_path / "crecsearch.lock"), "sleep", "30"])
    try:
        import time
        for _ in range(50):
            if subprocess.run(["flock", "-n", str(tmp_path / "crecsearch.lock"), "true"]).returncode:
                break
            time.sleep(0.05)
        r, calls = run("--incoming", f"{record}/incoming-1", "--current", f"{record}/current")
    finally:
        holder.kill()
        holder.wait()
    assert r.returncode != 0 and calls == []
    assert "nightly Record update is running" in r.stderr
    assert "crecsearch sync again" in r.stderr


@needs_bash
@pytest.mark.parametrize("args", [
    ["--incoming", "{r}/incoming-1/../incoming-1", "--current", "{r}/current"],
    ["--incoming", "{r}/../record/incoming-1", "--current", "{r}/current"],
    ["--incoming", "/tmp/incoming-1", "--current", "{r}/current"],
    ["--incoming", "{r}/current.old-1", "--current", "{r}/current"],
    ["--incoming", "{r}/incoming-missing", "--current", "{r}/current"],
    ["--incoming", "{r}/incoming-1", "--current", "{r}/other"],
    ["--incoming", "{r}/incoming-1", "--current", "{r}/current/"],
    ["--incoming", "{r}/incoming-1", "--current", "{r}/incoming-1"],
    ["--incoming", "{r}/incoming-1", "--incoming", "{r}/incoming-1", "--current", "{r}/current"],
    ["--incoming", "{r}/incoming-1", "--current", "{r}/current", "--current", "{r}/current"],
    ["--incoming", "{r}/incoming-1"],
    ["--current", "{r}/current"],
    ["--incoming"],
    ["--other", "x"],
])
def test_swap_wrapper_rejects_bad_arguments(tmp_path, args):
    record, run = _wrapper(tmp_path)
    r, calls = run(*[a.replace("{r}", str(record)) for a in args])
    assert r.returncode == 2, (args, r.stderr)
    assert calls == []  # neither compose nor chown ran


# M3: the indexer has its own network.

def test_indexer_has_its_own_egress_only_network():
    indexer = _indexer()
    nets = _list_items(indexer, "networks")
    assert nets == ["indexer"], nets
    assert "web" not in nets and "ipv4_address" not in indexer
    top = _block(_compose(), "networks:", 0)
    assert re.search(r"^  indexer: \{\}$", top, re.M)  # a plain bridge: it must reach govinfo
    assert "internal: true" not in top


# M4: the timer's zone and hour.

def _timer_install(tmp_path: Path, env_lines: str, compose_body: str, zones=("Europe/London",)):
    base = tmp_path / "base"
    (base / "src" / "deploy").mkdir(parents=True)
    for name in ("crecsearch-update.service", "crecsearch-update.timer"):
        shutil.copy(DEPLOY / name, base / "src" / "deploy" / name)
    (base / ".env").write_text(env_lines)
    _stub(base / "compose.sh", compose_body)
    units = tmp_path / "units"
    units.mkdir()
    zoneinfo = tmp_path / "zoneinfo"
    for z in zones:
        (zoneinfo / z).parent.mkdir(parents=True, exist_ok=True)
        (zoneinfo / z).write_text("")
    bindir = tmp_path / "bin"
    bindir.mkdir()
    _stub(bindir / "systemctl", "exit 0\n")
    script = _copy_script("install-search-timer.sh", tmp_path, {
        "BASE=/opt/templatemerge": f"BASE={base}",
        "UNIT_DIR=/etc/systemd/system": f"UNIT_DIR={units}",
        "ZONEINFO=/usr/share/zoneinfo": f"ZONEINFO={zoneinfo}",
    })
    env = dict(os.environ, PATH=f"{bindir}:{os.environ['PATH']}")
    r = subprocess.run(["bash", str(script)], capture_output=True, text=True, env=env)
    assert r.returncode == 0, r.stderr
    timer = (units / "crecsearch-update.timer").read_text()
    return re.search(r"^OnCalendar=(.*)$", timer, re.M).group(1), r.stdout


@needs_bash
def test_timer_uses_the_update_hour_in_the_site_time_zone(tmp_path):
    cal, out = _timer_install(tmp_path, "TEMPLATEMERGE_TZ=Europe/London\n", 'echo " 5"\n')
    assert cal == "*-*-* 05:00 Europe/London"
    assert "05:00 Europe/London" in out


@needs_bash
def test_timer_falls_back_to_3_and_utc(tmp_path):
    cal, _ = _timer_install(tmp_path, "TEMPLATEMERGE_SECRET=x\n", "exit 1\n")
    assert cal == "*-*-* 03:00 UTC"


@needs_bash
@pytest.mark.parametrize("tz", ["Mars/Olympus", "../../etc/passwd", "UTC; rm -rf /"])
def test_timer_ignores_an_unknown_or_odd_zone(tmp_path, tz):
    cal, _ = _timer_install(tmp_path, f"TEMPLATEMERGE_TZ={tz}\n", 'echo 4\n')
    assert cal == "*-*-* 04:00 UTC"


def test_update_hour_label_names_the_zone_and_update_sh():
    from webapp.app import SETTING_LABELS
    label = SETTING_LABELS["update_hour"]
    assert "time zone" in label and "update.sh" in label


# M7: SUDO_GID.

@pytest.mark.parametrize("script", ["setup.sh", "update.sh"])
def test_scripts_warn_when_sudo_gid_is_unset(script):
    text = _text(DEPLOY / script)
    assert "if [[ -z ${SUDO_GID:-} ]]" in text
    assert "Warning: SUDO_GID is not set" in text


# M1, Ruling G, M8: docs.

def test_mac_guide_shows_both_key_routes_without_echoing_the_key():
    guide = _text(ROOT / "crecsearch/README.md")
    file_at, export_at = guide.index("~/.config/crecsearch/govinfo_key"), guide.index(
        "export GOVINFO_API_KEY=")
    assert file_at < export_at
    assert not re.search(r"echo .*(KEY|key)", guide)
    decisions = _text(ROOT / "docs/build-decisions.md")
    assert ("Search Task 11: Ruling: the govinfo key may also be read from "
            "~/.config/crecsearch/govinfo_key on the Mac (never in the repo or Settings); the "
            "server uses GOVINFO_API_KEY in .env — cost if wrong: remove load_key's file fallback "
            "and one doc section.") in decisions


def test_docs_use_one_ssh_login_placeholder():
    guide = _text(ROOT / "crecsearch/README.md")
    web = _text(ROOT / "docs/web-setup.md")
    logins = set(re.findall(r"\b(\w+)@203\.0\.113\.10", guide + web))
    assert logins == {"ubuntu"}, logins
    assert "sudoers" in guide and "ubuntu ALL=(root)" in web


def _dockerignore_excludes(path: str) -> bool:
    """Whether .dockerignore keeps ``path`` (relative to the build context) out of the build.

    Docker's rules, as far as this file uses them: patterns are read in order, the last one that
    matches decides, ``!`` re-includes, and a pattern matching a folder covers what is inside it.
    """
    import fnmatch
    excluded = False
    for raw in _text(ROOT / ".dockerignore").splitlines():
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        negate = line.startswith("!")
        pattern = line.lstrip("!").rstrip("/")
        parts = path.split("/")
        prefixes = ["/".join(parts[:i]) for i in range(1, len(parts) + 1)]
        if any(fnmatch.fnmatchcase(p, pattern) for p in prefixes):
            excluded = not negate
    return excluded


def _dockerfile_copy_sources() -> list[str]:
    sources = []
    for line in _text(ROOT / "Dockerfile").splitlines():
        words = line.split()
        if not words or words[0] not in ("COPY", "ADD"):
            continue
        args = [w for w in words[1:] if not w.startswith("--")]
        sources += args[:-1]
    return sources


def test_dockerignore_lets_in_everything_the_dockerfile_copies():
    # Each COPY source must reach the build context, or `docker build` stops at that line.
    sources = _dockerfile_copy_sources()
    assert sources
    # A folder is let in through the files inside it that a later "!" pattern re-includes
    # (checked below); a file must get through itself.
    left_out = [s for s in sources if not (ROOT / s).is_dir() and _dockerignore_excludes(s)]
    assert not left_out, f".dockerignore keeps these out of the build: {left_out}"
    for folder in [s for s in sources if (ROOT / s).is_dir()]:
        # a package folder: pip needs its pyproject.toml, README.md and every source file
        needed = [ROOT / folder / "pyproject.toml", *(ROOT / folder / "src").rglob("*")]
        needed += [ROOT / folder / "README.md"] if (ROOT / folder / "README.md").exists() else []
        for f in needed:
            rel = f.relative_to(ROOT).as_posix()
            if f.is_file() and not any(s in rel for s in ("__pycache__", ".pyc", ".egg-info/")):
                assert not _dockerignore_excludes(rel), rel


def test_dockerignore_keeps_secrets_and_data_out():
    for path in (".env", "deploy/.env", ".git/config", ".venv/bin/python",
                 "templatemerge/tests/fixtures/outlook_sample.html", "crecsearch/tests/test_cli.py",
                 "crecsearch/scripts/crec_census.py", "webapp/tests/test_app.py"):
        assert _dockerignore_excludes(path), path
