"""Validate the file identities of a desktop delivery before opening any output."""
import os
import stat
from pathlib import Path, PureWindowsPath


def layout_pdf_path(workbook):
    path = Path(workbook)
    return str(path.with_name(path.stem + "-打印.pdf"))


def publication_lock_path(workbook):
    path = Path(workbook)
    return path.with_name("." + path.name + ".publish.lock")


def validate_output_paths(outputs, inputs=()):
    if outputs.get("XLS"):
        outputs = {**outputs, "XLS 发布锁": publication_lock_path(outputs["XLS"])}

    def identity(path):
        try:
            resolved = path.resolve()
            key = tuple(part.casefold() for part in resolved.parts)
        except RuntimeError as exc:  # pathlib reports a symlink loop on Python 3.12.
            raise ValueError(f"无法解析路径：{path}") from exc
        try:
            return key, path.stat()
        except FileNotFoundError:
            return key, None

    checked = []
    for role, raw in outputs.items():
        if not raw:
            continue
        path = Path(raw)
        # Win32 normalizes trailing dots/spaces and treats device names and streams specially.
        if os.name == "nt" and any(
            ":" in part or part.endswith((".", " ")) or PureWindowsPath(part).is_reserved()
            for part in path.parts if part not in (path.anchor, "..")
        ):
            raise ValueError(f"{role} 输出路径无效：{path}")
        key, info = identity(path)
        if info is not None and not stat.S_ISREG(info.st_mode):
            raise ValueError(f"{role} 输出路径不是普通文件：{path}")
        for other_role, other, other_key, other_info in checked:
            common = min(len(key), len(other_key))
            if key[:common] == other_key[:common] or (
                info and other_info and os.path.samestat(info, other_info)
            ):
                raise ValueError(f"输出路径冲突：{role} {path} / {other_role} {other}")
        checked.append((role, path, key, info))

    for raw in inputs:
        if not raw:
            continue
        source = Path(raw)
        source_key, source_info = identity(source)
        for role, path, key, info in checked:
            if key == source_key or (info and source_info and os.path.samestat(info, source_info)):
                raise ValueError(f"输出路径与输入冲突：{role} {path} / 输入 {source}")
