from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile


ROOT_DIR = Path(__file__).resolve().parent
APP_NAME = "ConversorExcelWordPDF"
DIST_DIR = ROOT_DIR / "dist"
BUILD_DIR = ROOT_DIR / "build"
RELEASE_DIR = ROOT_DIR / "release"


def detect_platform_tag() -> str:
    if sys.platform == "darwin":
        return "macos"
    if sys.platform.startswith("win"):
        return "windows"
    return "linux"


def ensure_pyinstaller() -> None:
    try:
        import PyInstaller  # noqa: F401
    except ImportError as exc:
        raise SystemExit(
            "PyInstaller nao esta instalado. Execute: pip install -r requirements-build.txt"
        ) from exc


def run_pyinstaller() -> Path:
    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--windowed",
        "--onedir",
        "--name",
        APP_NAME,
        "--collect-all",
        "tkinterdnd2",
        "--collect-all",
        "pypdf",
        str(ROOT_DIR / "app.py"),
    ]

    subprocess.run(cmd, cwd=ROOT_DIR, check=True)
    if sys.platform == "darwin":
        return DIST_DIR / f"{APP_NAME}.app"
    return DIST_DIR / APP_NAME


def zip_folder(source_dir: Path, archive_path: Path) -> None:
    archive_path.parent.mkdir(parents=True, exist_ok=True)

    if archive_path.exists():
        archive_path.unlink()

    with ZipFile(archive_path, "w", compression=ZIP_DEFLATED) as zip_file:
        for path in source_dir.rglob("*"):
            if path.is_file():
                zip_file.write(path, path.relative_to(source_dir.parent))


def zip_app_bundle(app_bundle: Path, archive_path: Path) -> None:
    archive_path.parent.mkdir(parents=True, exist_ok=True)

    if archive_path.exists():
        archive_path.unlink()

    with ZipFile(archive_path, "w", compression=ZIP_DEFLATED) as zip_file:
        for path in app_bundle.rglob("*"):
            if path.is_file():
                zip_file.write(path, path.relative_to(app_bundle.parent))


def create_macos_dmg(app_bundle: Path, dmg_path: Path) -> None:
    dmg_path.parent.mkdir(parents=True, exist_ok=True)

    if dmg_path.exists():
        dmg_path.unlink()

    with tempfile.TemporaryDirectory(prefix="dmg_stage_") as stage_dir:
        stage_path = Path(stage_dir)
        staged_app = stage_path / app_bundle.name
        shutil.copytree(app_bundle, staged_app)

        applications_link = stage_path / "Applications"
        if not applications_link.exists():
            applications_link.symlink_to(Path("/Applications"), target_is_directory=True)

        volume_name = f"{APP_NAME} Installer"
        subprocess.run(
            [
                "hdiutil",
                "create",
                "-volname",
                volume_name,
                "-srcfolder",
                str(stage_path),
                "-ov",
                "-format",
                "UDZO",
                str(dmg_path),
            ],
            cwd=ROOT_DIR,
            check=True,
        )


def main() -> None:
    ensure_pyinstaller()

    if BUILD_DIR.exists():
        shutil.rmtree(BUILD_DIR)
    if DIST_DIR.exists():
        shutil.rmtree(DIST_DIR)

    built_path = run_pyinstaller()
    platform_tag = detect_platform_tag()

    if sys.platform == "darwin":
        artifact = RELEASE_DIR / f"{APP_NAME}-{platform_tag}.dmg"
        create_macos_dmg(built_path, artifact)
    else:
        artifact = RELEASE_DIR / f"{APP_NAME}-{platform_tag}.zip"
        zip_folder(built_path, artifact)

    print(f"Build concluido: {artifact}")


if __name__ == "__main__":
    main()
