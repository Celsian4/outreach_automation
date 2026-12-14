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
    assert cpu < dockerfile.index('".[search]"')
    assert re.search(r"^ARG MODEL_ID=" + re.escape(DEFAULTS["model"]) + "$", dockerfile, re.M)
    assert "HF_HOME=/srv/models" in dockerfile
    assert dockerfile.index("SentenceTransformer") < dockerfile.index("HF_HUB_OFFLINE=1")
    assert dockerfile.index("USER app") > dockerfile.index("SentenceTransformer")


def test_search_requirements_are_separate_and_unpinned():
    text = _text(DEPLOY / "requirements-search.txt")
    code = [ln.strip() for ln in text.splitlines() if ln.strip() and not ln.startswith("#")]
    assert code == ["sentence-transformers"]
    assert "unpinned" in text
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
    assert args[1:] == ["run", "--rm", "--no-deps", "-T", "indexer"]
    assert "Type=oneshot" in service


@pytest.mark.parametrize("script", ["setup.sh", "update.sh"])
def test_scripts_install_the_update_timer_from_the_update_hour_setting(script):
    text = _text(DEPLOY / script)
    assert "install-search-timer.sh" in text
    helper = _text(DEPLOY / "install-search-timer.sh")
    assert "update_hour" in helper and "crecsearch-update.timer" in helper
    assert "systemctl enable --now crecsearch-update.timer" in helper
    assert "|| hour=3" in helper or "hour=3" in helper  # default when the site isn't up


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
    guide = _text(ROOT / "docs/record-search.md")
    for needle in ("crecsearch index", "crecsearch pause", "crecsearch status", "crecsearch sync",
                   "crecsearch sources add", "crecsearch sources remove", "crecsearch config",
                   "GOVINFO_API_KEY", "Another crecsearch process is writing", "is damaged"):
        assert needle in guide, needle
