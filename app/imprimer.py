"""Called by the Word macro (pythonw, no console): build the tablet PDF from a job folder, keep a copy, send it.

    pythonw -m app.imprimer --job "<dossier>"      (dossier = document.pdf + commentaires.json written by the macro)
    python  -m app.imprimer --job "<dossier>" --sans-envoi   (build only, opens nothing: for checking)

The job folder is deleted after a successful send. Errors go to data/logs/imprimante.log and to a message box.
"""
from __future__ import annotations

import argparse
import json
import logging
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data"
log = logging.getLogger("imprimante")

DEFAULTS = {"dossier_remarkable": "Révision Word", "inclure_resolus": True, "garder_copies": True, "jeton_remarkable": ""}


def settings() -> dict:
    cfg = dict(DEFAULTS)
    try:
        cfg.update(json.loads((ROOT / "config.json").read_text(encoding="utf-8-sig")))
    except (OSError, ValueError):
        pass
    return cfg


def token_dir(cfg: dict) -> Path | None:
    """Folder holding remarkable.json: the one configured, ours, or the one of agent-taches (same tablet, no new pairing)."""
    candidates = [Path(cfg["jeton_remarkable"]).parent] if cfg.get("jeton_remarkable") else []
    candidates += [DATA, ROOT.parent / "agent-taches" / "data"]
    return next((d for d in candidates if (d / "remarkable.json").exists()), None)


def notify(title: str, text: str, error: bool = False) -> None:
    log.log(logging.ERROR if error else logging.INFO, "%s : %s", title, text)
    if sys.platform != "win32":
        print(f"{title} : {text}")
        return
    import ctypes
    flags = 0x10 if error else 0x40  # MB_ICONERROR / MB_ICONINFORMATION
    flags |= 0x40000  # MB_TOPMOST
    try:  # a success closes itself after 4 s; an error waits for OK
        ctypes.windll.user32.MessageBoxTimeoutW(None, text, title, flags, 0, 0 if error else 4000)
    except Exception:  # noqa: BLE001
        ctypes.windll.user32.MessageBoxW(None, text, title, flags)


def safe_name(s: str) -> str:
    s = re.sub(r"[^\w .\-]", "_", s, flags=re.UNICODE).strip(" .")
    return s[:80] or "Document"


def run(job: Path, send: bool = True) -> Path:
    cfg = settings()
    from . import marquage
    meta = json.loads((job / "commentaires.json").read_text(encoding="utf-8-sig"))
    stem = Path(str(meta.get("document") or "Document")).stem
    stamp = datetime.now().strftime("%Y-%m-%d %Hh%M")
    out_dir = DATA / "envois"
    out = out_dir / f"{stamp} {safe_name(stem)}.pdf"
    summary = marquage.build(job / "document.pdf", job / "commentaires.json", out, bool(cfg["inclure_resolus"]))
    # keep the comment positions next to the PDF: the future revision loop needs to know which pages were added
    out.with_suffix(".json").write_text(json.dumps({**meta, "resume": summary}, ensure_ascii=False, indent=1), encoding="utf-8")
    log.info("PDF %s : %s", out.name, summary)
    if not send:
        return out

    from . import remarkable
    tdir = token_dir(cfg)
    if tdir is None:
        raise remarkable.RemarkableError("Tablette non jumelée : lancez « Jumeler la reMarkable » (voir README).")
    name = f"{stem} · {stamp}.pdf"
    folder = str(cfg.get("dossier_remarkable") or "").strip()
    try:
        if folder:
            remarkable.upload_to_folder(tdir, out, name, folder)
        else:
            remarkable.upload(tdir, out, name)
    except remarkable.SyncFormatError:
        log.warning("dossier impossible (format du nuage) : envoi à la racine")
        remarkable.upload(tdir, out, name)
        folder = ""
    if not cfg["garder_copies"]:
        out.unlink(missing_ok=True)
        out.with_suffix(".json").unlink(missing_ok=True)
    shutil.rmtree(job, ignore_errors=True)
    n = summary["commentaires"]
    where = f"dossier « {folder} »" if folder else "« Mon reMarkable »"
    notify("Imprimante reMarkable", f"« {stem} » envoyé dans {where}\n{n} commentaire{'s' if n > 1 else ''}.")
    return out


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--job", required=True)
    ap.add_argument("--sans-envoi", action="store_true")
    a = ap.parse_args()
    (DATA / "logs").mkdir(parents=True, exist_ok=True)
    logging.basicConfig(filename=DATA / "logs" / "imprimante.log", level=logging.INFO, encoding="utf-8",
                        format="%(asctime)s %(levelname)s %(message)s")
    try:
        out = run(Path(a.job), send=not a.sans_envoi)
        if a.sans_envoi:
            print(out)
        return 0
    except Exception as e:  # noqa: BLE001 — never die silently under pythonw
        log.exception("échec")
        notify("Imprimante reMarkable — échec", f"{e}\n\nDétails : {DATA / 'logs' / 'imprimante.log'}", error=True)
        return 1


if __name__ == "__main__":
    sys.exit(main())
