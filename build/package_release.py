"""Validate three frozen Windows executables, then stage four public downloads."""
import hashlib
import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import zipfile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from app_gui import VERSION


def verify(exe, config, gui):
    print(f"Starting isolated smoke test for {exe.name}", flush=True)
    if gui:
        from win32api import GetFileVersionInfo, HIWORD, LOWORD
        info = GetFileVersionInfo(str(exe), "\\")
        ms, ls = info["FileVersionMS"], info["FileVersionLS"]
        if (HIWORD(ms), LOWORD(ms), HIWORD(ls), LOWORD(ls)) != (*map(int, VERSION.split(".")), 0):
            raise ValueError(f"Incorrect file version for {exe.name}")
    else:
        subprocess.run([exe, "--help"], check=True, timeout=45)
    # A registered but absent target exercises process discovery, with no audio
    # session or Explorer required on headless Windows CI.
    initial = json.dumps({"selected_procs": [str(config.with_suffix(".exe"))]})
    config.write_text(initial, encoding="utf-8")
    subprocess.run([exe, "--config", config, "--smoke-test", "2"], check=True, timeout=45)
    if config.read_text(encoding="utf-8") != initial or config.with_suffix(".audio-state.json").exists():
        raise RuntimeError("Isolated idle run modified settings or created an audio journal")
    if gui:
        log = config.with_suffix(".log").read_text(encoding="utf-8")
        if " ERROR " in log or "Traceback" in log:
            raise RuntimeError(log)
        if log.strip():
            print(log.strip())


def main():
    dist = Path(sys.argv[1]).resolve()
    folder = dist / "GalBGMController"
    single = dist / "GalBGMController-single.exe"
    cli = dist / "GalBGMController-CLI.exe"
    with tempfile.TemporaryDirectory() as work:
        for exe in (folder / "GalBGMController.exe", single, cli):
            verify(exe, Path(work) / (exe.stem + ".json"), exe != cli)
    out = dist / "upload"
    out.mkdir(exist_ok=True)
    archive = out / f"GalBGMController-v{VERSION}-Windows-x64.zip"
    files = (archive, out / single.name, out / cli.name)
    sums = out / "SHA256SUMS.txt"
    if set(out.iterdir()) - {*files, sums}:
        raise ValueError("Unexpected files in upload directory")
    with zipfile.ZipFile(archive, "w", compression=zipfile.ZIP_DEFLATED) as package:
        for suffix in ("cmd", "ps1"):
            helper = ROOT / "build" / f"Update-Desktop-Shortcut.{suffix}"
            package.write(helper, helper.name)
        for file in sorted(folder.rglob("*")):
            if file.is_file():
                package.write(file, file.relative_to(dist))
    with zipfile.ZipFile(archive) as package:
        if package.testzip() is not None:
            raise RuntimeError("Archive verification failed")
    for src in (single, cli):
        shutil.copyfile(src, out / src.name)
    with sums.open("w", encoding="ascii", newline="\n") as stream:
        for file in files:
            with file.open("rb") as data:
                digest = hashlib.file_digest(data, "sha256").hexdigest()
            stream.write(f"{digest}  {file.name}\n")
    print(sums.read_text())


if __name__ == "__main__":
    main()
