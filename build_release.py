"""Build a fresh local release, self-test it, record provenance, never install deps."""
import argparse
from datetime import datetime, timezone
import hashlib
from importlib.metadata import version
import json
from pathlib import Path
import platform
import re
import subprocess
import sys
import zipfile
from version import VERSION

ROOT = Path(__file__).resolve().parent
SOURCE_FILES = (
    "bili_follow_manager.py", "bili_follow_manager_gui.py", "follow_policy.py", "storage.py",
    "runtime_models.py", "request_control.py", "execution_review.py", "task_control.py",
    "task_metrics.py", "task_progress.py", "activity_analysis.py", "ai_advice.py", "offline_self_test.py", "version.py",
    "partition_map.json", "VERSION", "BiliFollowManager.spec", "build_release.py", "build_exe.bat",
)


def sha256(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--build-id", default=datetime.now().strftime("%Y%m%d-%H%M%S"))
    args = parser.parse_args()
    if not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._-]*", args.build_id):
        parser.error("build-id must be a simple new directory name")
    release = ROOT / "release" / args.build_id
    work = ROOT / "build" / args.build_id
    archive = ROOT / "release" / ("BiliFollowManager_" + VERSION + ".zip")
    if any(path.exists() for path in (release, work, archive)):
        parser.error("Release/work/ZIP target already exists; refusing to overwrite")
    if (ROOT / "VERSION").read_text(encoding="utf-8").strip() != VERSION:
        parser.error("VERSION and version.py differ")
    dependencies = {name: version(name) for name in
                    ("PyInstaller", "pyinstaller-hooks-contrib", "requests", "openpyxl", "qrcode", "Pillow")}
    sources = {name: sha256(ROOT / name) for name in SOURCE_FILES}
    release.mkdir(parents=True)
    command = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--distpath", str(release),
               "--workpath", str(work / "work"), str(ROOT / "BiliFollowManager.spec")]
    subprocess.run(command, cwd=ROOT, check=True)
    if sources != {name: sha256(ROOT / name) for name in SOURCE_FILES}:
        raise RuntimeError("Sources changed during packaging; build is not accepted")
    exe = release / "BiliFollowManager.exe"
    report = release / "offline-selftest.json"
    subprocess.run([str(exe), "--offline-self-test", "--self-test-report", str(report)],
                   cwd=release, check=True, timeout=180)
    selftest = json.loads(report.read_text(encoding="utf-8"))
    if not selftest.get("passed") or selftest.get("version") != VERSION:
        raise RuntimeError("Packaged self-test failed")
    for name in ("README.md", "VERSION", "LICENSE"):
        (release / name).write_bytes((ROOT / name).read_bytes())
    (release / "BUILD_DEPENDENCIES.lock").write_text(
        "# Actual local build dependencies; no installation performed\n"
        + "# Python " + platform.python_version() + "\n"
        + "\n".join(f"{name}=={value}" for name, value in sorted(dependencies.items())) + "\n", encoding="utf-8")
    manifest = {"version": VERSION, "build_id": args.build_id, "built_at_utc": datetime.now(timezone.utc).isoformat(),
                "python": platform.python_version(), "platform": platform.platform(), "dependencies": dependencies,
                "source_sha256": sources, "exe_sha256": sha256(exe), "selftest": selftest,
                "real_account_acceptance": "not performed", "manual_visual_acceptance": "not performed"}
    (release / "BUILD_MANIFEST.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    allowed = ("BiliFollowManager.exe", "README.md", "VERSION", "LICENSE", "BUILD_DEPENDENCIES.lock", "BUILD_MANIFEST.json", "offline-selftest.json")
    with zipfile.ZipFile(archive, "x", compression=zipfile.ZIP_DEFLATED) as bundle:
        for name in allowed:
            bundle.write(release / name, arcname=name)
    evidence = {"version": VERSION, "build_id": args.build_id, "exe_sha256": sha256(exe),
                "zip_sha256": sha256(archive), "selftest": selftest}
    evidence_path = ROOT / "review-artifacts" / (args.build_id + "-build.json")
    evidence_path.parent.mkdir(exist_ok=True)
    with evidence_path.open("x", encoding="utf-8") as handle:
        json.dump(evidence, handle, ensure_ascii=False, indent=2)
    print(json.dumps(evidence, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
