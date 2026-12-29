"""Import and embed the OCR'd Globe pages on Colab, straight from Google Drive. Run by
colab_globe_index.sh (see there for the commands and the settings); safe to run again at any time.

    python globe_index_colab.py [--check | --stop-after import]

1. The pages (OUT, on Drive) are imported into a new index on this machine's own disk (HOME),
   after checking against the PDFs that none is missing. No GPU needed. The import is saved to
   SAVE on Drive as CRECSearch.tar, so it happens once.
2. With a GPU, the passages are embedded in chunks of CHUNK_MINUTES, a copy of the index saved
   to SAVE after each; without one, it says to change the runtime and stops.
3. The finished index is saved to SAVE as CRECSearch-final.tar (with its .sha256), which
   unpack_from_colab.sh brings to the Mac.

A new runtime carries on from the newest copy in SAVE. The PDFs and OCR output are only read.
--check only makes sure that every PDF opens and has a name the import can read (before the OCR).
"""
from __future__ import annotations

import argparse
import importlib.util
import os
import shutil
import subprocess
import sys
import time
from dataclasses import dataclass
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "src"))

from crecsearch import colab  # noqa: E402
from crecsearch.index import Index  # noqa: E402
from crecsearch.indexer import _read_config  # noqa: E402

DRIVE = "/content/drive/MyDrive"
# the model version Carter's main index was embedded with: another would give other vectors
MODEL_REVISION = "f9972ac22e696a105c482202646979e33e4b5a1e"
GB = 1024 ** 3
PDF_LIST = "pdfs.txt"  # in SAVE: the PDFs the saved import was made from


@dataclass
class Settings:
    trial: Path          # the folder with out/ and pdfs/
    save: Path           # where the index is saved on Drive
    home: Path           # the index on this machine
    engine: str = "paddle"
    minutes: float = 60
    readers: int = 32
    allow_missing: bool = False
    model_revision: str = MODEL_REVISION

    @classmethod
    def from_env(cls, env=os.environ) -> "Settings":
        return cls(trial=Path(env.get("TRIAL") or f"{DRIVE}/globe-ocr-trial"),
                   save=Path(env.get("SAVE") or f"{DRIVE}/globe-index"),
                   home=Path(env.get("HOME_DIR") or "/content/CRECSearch-globe-ocr"),
                   engine=env.get("ENGINE") or "paddle",
                   minutes=float(env.get("CHUNK_MINUTES") or 60),
                   readers=int(env.get("READERS") or 32),
                   allow_missing=env.get("ALLOW_MISSING") == "1",
                   model_revision=env.get("MODEL_REVISION") or MODEL_REVISION)

    @property
    def source(self) -> str:
        return f"globe-{self.engine}"


def say(text: str) -> None:
    print(text, flush=True)


def crecsearch(argv: list[str]) -> str:
    """Run one crecsearch command and return its output; stops the script if it fails."""
    proc = subprocess.run([sys.executable, "-m", "crecsearch", *argv], capture_output=True,
                          text=True, env={**os.environ, "PYTHONPATH": str(HERE.parent / "src")})
    if proc.returncode != 0:
        raise SystemExit(f"crecsearch {' '.join(argv)} failed:\n{proc.stdout}{proc.stderr}")
    return proc.stdout


def run_chunk(s: Settings) -> int:
    """Embed for CHUNK_MINUTES (then it pauses cleanly); returns the exit code."""
    return subprocess.run(
        colab.chunk_command(sys.executable, s.home, int(s.minutes * 60), progress="bar"),
        env={**os.environ, "PYTHONPATH": str(HERE.parent / "src")}).returncode


def _import_ocr():
    spec = importlib.util.spec_from_file_location("import_ocr", HERE / "import_ocr.py")
    mod = importlib.util.module_from_spec(spec)
    sys.modules["import_ocr"] = mod
    spec.loader.exec_module(mod)
    return mod


def import_main(argv: list[str]) -> int:
    return _import_ocr().main(argv)


def check_pdfs(s: Settings) -> None:
    """Stop, naming them, if any PDF doesn't open or has a name the import couldn't read."""
    import pypdfium2 as pdfium

    ocr, bad, total = _import_ocr(), [], 0
    paths = sorted((s.trial / "pdfs").glob("*.pdf"))
    if not paths:
        raise SystemExit(f"No PDFs in {s.trial / 'pdfs'}: put them there first (is Google Drive connected?).")
    for path in paths:
        if ocr.parse_name(path.stem) is None:
            bad.append(f"  {path.name}: rename it like congress-37-session-2-part-2.pdf or "
                       "congress-37-session-2-appendix.pdf")
            continue
        try:
            doc = pdfium.PdfDocument(str(path))
            pages = len(doc)
            doc.close()
        except pdfium.PdfiumError as exc:
            bad.append(f"  {path.name}: not a readable PDF, download it again ({exc})")
            continue
        try:
            links = ocr.page_links(s.trial / "pdfs", path.stem, pages)
        except (SystemExit, ValueError, KeyError) as exc:
            bad.append(f"  {path.stem}{ocr.SOURCES}: {exc}")
            continue
        total += pages
        say(f"  {path.name}: {pages:,} pages{' (Internet Archive scans)' if links else ''}")
    if bad:
        raise SystemExit("Fix these files first; nothing was started:\n" + "\n".join(bad))
    say(f"{len(paths)} PDFs, {total:,} pages.")


def check_same_pdfs(s: Settings) -> None:
    """PDFs added after the saved import would be left out in silence."""
    if not (s.save / PDF_LIST).is_file() or not (s.trial / "pdfs").is_dir():
        return
    new = sorted({p.name for p in (s.trial / "pdfs").glob("*.pdf")}
                 - set((s.save / PDF_LIST).read_text().splitlines()))
    if new:
        raise SystemExit(f"{s.save} already holds an index made without: {', '.join(new)}. Put new PDFs in a "
                         "folder of their own (TRIAL=...), or give SAVE=... another folder to index all of these "
                         "again; pages already read are not read again.")


def saved(folder: Path, name: str) -> bool:
    """A finished tar: its .sha256 is written last."""
    return (folder / name).is_file() and (folder / f"{name}.sha256").is_file()


def get_index(s: Settings) -> None:
    """HOME with every page imported: already here, or from Drive, or imported now."""
    if saved(s.save, colab.HOME_TAR) and (s.save / colab.MANIFEST).is_file():
        if s.home.exists() and not (s.home / "IMPORTED").exists():  # an import cut off on this machine
            shutil.rmtree(s.home)
        if s.home.exists():
            say(f"Using the index already on this machine ({s.home}).")
        else:
            say(f"Restored: {colab.restore(s.save, s.home)}")
        return
    for folder in (s.trial / "out", s.trial / "pdfs"):
        if not folder.is_dir():
            raise SystemExit(f"No folder {folder}. Is Google Drive connected, and is TRIAL right?")
    if not (s.home / "IMPORTED").exists():
        with Index(s.home) as ix:
            ix.config.set("model_revision", s.model_revision)
            enabled = {s.source: [1833, 1873]}
            ix.config.set_sources_enabled(enabled)
        say("Importing the pages from Drive (first counting the PDFs' pages, which shows nothing "
            "for a few minutes)...")
        code = import_main([str(s.trial / "out"), str(s.home), "--engine", s.engine,
                            "--pdfs", str(s.trial / "pdfs"), "--resume", "--no-garbled",
                            "--readers", str(s.readers),
                            *(["--allow-missing"] if s.allow_missing else [])])
        if code != 0:
            raise SystemExit("Not everything could be imported (see above), so nothing was saved. The "
                             "PDFs done are kept on this machine: run this again once it is fixed, or "
                             "with ALLOW_MISSING=1 to leave the missing pages out.")
        (s.home / "IMPORTED").write_text(time.strftime("%Y-%m-%d %H:%M:%S\n"))
    say("Saving the import to Drive...")
    digest = colab.write_tar(s.home, s.save / colab.HOME_TAR, raw=True)
    # this index's own settings, for unpack_from_colab.sh to put back after the GPU's
    cfg = _read_config(s.home)
    (s.save / colab.MAC_SETTINGS).write_text(
        "".join(f"{name}={cfg.get(name)}\n" for name in colab.GPU_SETTINGS))
    (s.save / PDF_LIST).write_text("".join(f"{p.name}\n" for p in sorted((s.trial / "pdfs").glob("*.pdf"))))
    colab.write_sums(s.save / colab.MANIFEST, {colab.HOME_TAR: digest})
    say(f"Saved ({(s.save / colab.HOME_TAR).stat().st_size / GB:.1f} GB).")


def status(s: Settings) -> colab.StatusSummary:
    return colab.parse_status(crecsearch(colab.cli_args("status", s.home)))


def embed_all(s: Settings, gpu: str, chunk=run_chunk) -> None:
    for name, value in colab.gpu_settings(gpu).items():
        crecsearch(colab.cli_args("config-set", s.home, name, value))
    start, first = time.time(), status(s)
    while True:
        now = status(s)
        say(f"\n=== {now.indexed} PDFs embedded, {now.downloaded} to go, {now.passages:,} passages saved ===")
        done = now.indexed - first.indexed
        if done and now.downloaded:
            left = (time.time() - start) / done * now.downloaded
            say(f"About {left / 3600:.1f} hours left at this speed.")
        if now.downloaded == 0:
            break
        code = chunk(s)
        if code not in (0, 3):
            raise SystemExit(f"The embedding stopped with exit code {code} (see above). Nothing saved is "
                             "lost; run this again to carry on.")
        after = status(s)
        if after.downloaded == now.downloaded and after.passages == now.passages:
            raise SystemExit("Nothing was embedded in this round (out of GPU memory, perhaps); see "
                             f"{s.home}/index-warnings.log. Run this again to carry on.")
        if after.downloaded:
            say("Saving a copy to Drive...")
            say(f"Saved {colab.save_checkpoint(s.home, s.save).name}.")
    if now.failed:
        say(f"WARNING: {now.failed} PDFs could not be indexed and are not searchable:")
        say(crecsearch(colab.cli_args("status", s.home)))


def finish(s: Settings) -> None:
    for name, value in colab.read_settings(s.save / colab.MAC_SETTINGS).items():
        crecsearch(colab.cli_args("config-set", s.home, name, value))
    with Index(s.home, readonly=True) as ix:
        stored = sum(sum(v.values()) for v in ix.coverage().values())
        vectors = sum(len(ids) for _, ids in ix.vectors())
        marked = dict(ix.conn.execute("SELECT chamber, count(*) FROM passages WHERE chamber IN "
                                      "('index', 'unnumbered') GROUP BY chamber"))
    if not stored or stored != vectors:
        raise SystemExit(f"The index holds {stored:,} passages but {vectors:,} vectors; not saved.")
    say(f"{stored:,} passages, of which {marked.get('index', 0):,} from the Roman-numbered pages and "
        f"{marked.get('unnumbered', 0):,} from unnumbered ones.")
    final = s.save / colab.FINAL_TAR
    say(f"Writing {final} ...")
    colab.write_tar(s.home, final, raw=True)
    os.sync()
    say(f"Done: {final.stat().st_size / GB:.1f} GB. Wait until Google Drive shows {colab.FINAL_TAR} and "
        f"{colab.FINAL_TAR}.sha256 before closing the session.")


def gpu_name() -> str | None:
    try:
        out = subprocess.run(["nvidia-smi", "--query-gpu=name", "--format=csv,noheader"],
                             capture_output=True, text=True)
    except OSError:
        return None
    return out.stdout.strip().splitlines()[0] if out.returncode == 0 and out.stdout.strip() else None


def install_embedding() -> None:
    """What the embedding needs, at the project's versions, keeping Colab's own PyTorch."""
    import importlib.metadata as md

    install, _ = colab.search_requirements(HERE.parent / "pyproject.toml")
    keep = Path("/tmp/colab-constraints.txt")
    lines = []
    for name in colab.COLAB_PROVIDES:
        try:
            lines.append(f"{name}=={md.version(name)}\n")
        except md.PackageNotFoundError:
            pass
    keep.write_text("".join(lines))
    say("Installing the embedding software (a minute or two)...")
    subprocess.run([sys.executable, "-m", "pip", "install", "-q", "-c", str(keep), *install], check=True)


def main(argv: list[str] | None = None, *, settings: Settings | None = None, gpu=gpu_name,
         install=install_embedding, chunk=run_chunk) -> int:
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--stop-after", choices=("import",), help="don't embed, even with a GPU")
    p.add_argument("--check", action="store_true", help="only check the PDFs' names and that they open")
    args = p.parse_args(argv)
    s = settings or Settings.from_env()
    if args.check:
        check_pdfs(s)
        return 0
    if not s.save.parent.is_dir():
        raise SystemExit(f"No folder {s.save.parent}: connect Google Drive first.")
    s.save.mkdir(exist_ok=True)
    check_same_pdfs(s)
    if saved(s.save, colab.FINAL_TAR):
        say(f"The index is finished: {s.save / colab.FINAL_TAR}. (To build it again, move that file away.)")
        return 0
    get_index(s)
    if args.stop_after == "import":
        return 0
    if (name := gpu()) is None:
        say("\nThe import is done and saved. This runtime has no GPU: choose Runtime > Change runtime type "
            "> L4 GPU, connect Drive, and run the same command again to embed.")
        return 0
    say(f"GPU: {name}")
    install()
    embed_all(s, name, chunk)
    finish(s)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
