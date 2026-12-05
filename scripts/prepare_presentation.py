#!/usr/bin/env python3
"""把旧版 .ppt 无界面转换为 .pptx；不使用鼠标、键盘或桌面自动化。"""

from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any


CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def candidate_soffice_paths() -> list[Path]:
    return [
        Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
        Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
        Path("/usr/bin/libreoffice"),
        Path("/usr/bin/soffice"),
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
    ]


def find_soffice() -> str | None:
    configured = os.environ.get("LIBREOFFICE_PATH", "").strip()
    if configured and Path(configured).is_file():
        return configured
    for executable in ("soffice", "libreoffice"):
        found = shutil.which(executable)
        if found:
            return found
    for path in candidate_soffice_paths():
        if path.is_file():
            return str(path)
    return None


def validate_pptx(path: Path) -> None:
    if not path.is_file() or path.stat().st_size < 100:
        raise RuntimeError(f"转换后未找到有效 PPTX：{path}")
    with path.open("rb") as handle:
        if handle.read(4) != b"PK\x03\x04":
            raise RuntimeError(f"转换结果不是有效的 PPTX 文件：{path}")


def convert_with_libreoffice(
    input_path: Path,
    output_dir: Path,
    executable: str,
) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    command = [
        executable,
        "--headless",
        "--convert-to",
        "pptx",
        "--outdir",
        str(output_dir),
        str(input_path),
    ]
    completed = subprocess.run(
        command,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=240,
        creationflags=CREATE_NO_WINDOW,
    )
    expected = output_dir / f"{input_path.stem}.pptx"
    if completed.returncode != 0 or not expected.exists():
        details = (completed.stderr or completed.stdout or "").strip()
        raise RuntimeError(f"LibreOffice 无界面转换失败：{details or completed.returncode}")
    validate_pptx(expected)
    return expected


def convert_with_hidden_powerpoint(input_path: Path, output_path: Path) -> Path:
    if os.name != "nt":
        raise RuntimeError("PowerPoint 无界面转换仅在 Windows 上可用")
    helper = Path(__file__).with_name("convert_ppt_with_powerpoint.ps1")
    if not helper.is_file():
        raise RuntimeError(f"缺少 PowerPoint 转换脚本：{helper}")
    powershell = shutil.which("powershell") or shutil.which("pwsh")
    if not powershell:
        raise RuntimeError("找不到 PowerShell")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    completed = subprocess.run(
        [
            powershell,
            "-NoProfile",
            "-NonInteractive",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(helper),
            "-InputPath",
            str(input_path),
            "-OutputPath",
            str(output_path),
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=240,
        creationflags=CREATE_NO_WINDOW,
    )
    if completed.returncode != 0 or not output_path.exists():
        details = (completed.stderr or completed.stdout or "").strip()
        raise RuntimeError(f"PowerPoint 无界面转换失败：{details or completed.returncode}")
    validate_pptx(output_path)
    return output_path


def prepare_presentation(
    input_path: Path,
    work_dir: Path,
    *,
    converter: str = "auto",
) -> dict[str, Any]:
    input_path = input_path.expanduser().resolve()
    if not input_path.is_file():
        raise FileNotFoundError(f"找不到演示文稿：{input_path}")
    suffix = input_path.suffix.lower()
    if suffix == ".pptx":
        validate_pptx(input_path)
        return {
            "source_file": str(input_path),
            "working_file": str(input_path),
            "converted": False,
            "conversion_method": "none",
        }
    if suffix != ".ppt":
        raise ValueError("仅支持 .ppt 和 .pptx 文件")

    work_dir.mkdir(parents=True, exist_ok=True)
    errors: list[str] = []
    if converter in {"auto", "libreoffice"}:
        soffice = find_soffice()
        if soffice:
            try:
                converted = convert_with_libreoffice(input_path, work_dir, soffice)
                return {
                    "source_file": str(input_path),
                    "working_file": str(converted),
                    "converted": True,
                    "conversion_method": "LibreOffice 无界面转换",
                }
            except Exception as exc:
                errors.append(str(exc))
        elif converter == "libreoffice":
            errors.append("未找到 LibreOffice")

    if converter in {"auto", "powerpoint"} and os.name == "nt":
        target = work_dir / f"{input_path.stem}.pptx"
        try:
            converted = convert_with_hidden_powerpoint(input_path, target)
            return {
                "source_file": str(input_path),
                "working_file": str(converted),
                "converted": True,
                "conversion_method": "PowerPoint 无界面转换",
            }
        except Exception as exc:
            errors.append(str(exc))

    detail = "；".join(errors) if errors else "当前环境没有可用的转换器"
    raise RuntimeError(
        "无法把 .ppt 转换为 .pptx。"
        "请安装 LibreOffice，或在已安装 Microsoft PowerPoint 的 Windows 环境运行。"
        f" 详情：{detail}"
    )


def main() -> int:
    parser = argparse.ArgumentParser(description="无界面准备 PPT/PPTX 文件")
    parser.add_argument("input", type=Path, help=".ppt 或 .pptx 文件")
    parser.add_argument("--work-dir", type=Path, required=True, help="转换结果目录")
    parser.add_argument(
        "--converter",
        choices=("auto", "libreoffice", "powerpoint"),
        default="auto",
        help="转换方式；默认优先 LibreOffice，再尝试隐藏的 PowerPoint",
    )
    args = parser.parse_args()
    try:
        result = prepare_presentation(
            args.input,
            args.work_dir,
            converter=args.converter,
        )
    except Exception as exc:
        print(f"准备演示文稿失败：{exc}", file=sys.stderr)
        return 1
    print(result["working_file"])
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
