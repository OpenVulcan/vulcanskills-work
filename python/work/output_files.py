"""Publish newly generated office files without replacing an existing path.
发布新生成的办公文件，并保护已有路径。
"""

from collections.abc import Callable
from contextlib import ExitStack, contextmanager
from hashlib import file_digest
from os import fsync, link, name, path as os_path, rename
from pathlib import Path
from stat import S_ISREG
from tempfile import NamedTemporaryFile
from uuid import uuid4
from typing import BinaryIO
from zipfile import ZipFile

from work.local_files import MAX_INPUT_BYTES, validate_expanded_size


def work_destination(args: dict, context: dict, extension: str) -> str:
    if args.get("intermediate") is True and "output_path" not in args:
        workspace = Path(context["workspace"])
        if not workspace.is_absolute() or not workspace.is_dir():
            raise ValueError("An intermediate requires an existing absolute workspace.")
        return str(workspace / f".vulcan-work-{uuid4().hex}{extension}")
    if "intermediate" in args or "output_path" not in args:
        raise ValueError("Choose either intermediate=true or an unused output_path.")
    return args["output_path"]


def file_identity(path: Path) -> str:
    info = path.lstat()
    if not S_ISREG(info.st_mode) or info.st_size > MAX_INPUT_BYTES:
        raise ValueError("Invalid intermediate file.")
    with path.open("rb") as stream:
        digest = file_digest(stream, "sha256").hexdigest()
    return f"{info.st_dev}:{info.st_ino}:{info.st_size}:{info.st_mtime_ns}:{digest}:{info.st_ctime_ns}"


def stage_receipt(args: dict, result: dict, next_action: str) -> dict:
    if not args.get("intermediate"):
        return result
    return {**result, "intermediate": True, "stage_identity": file_identity(Path(result["output_path"])),
            "next_action": next_action,
            "next_step": "Pass this output_path as path and use an unused final output_path. "
                         "Work removes the unchanged intermediate after success."}


def finish_stage(args: dict, context: dict, *, preserve_formulas: bool = False) -> dict:
    # Only the host can return this agent's receipt. Never discover scratch files by scanning.
    # 只接收宿主为本会话回传的凭据，不通过扫描或文件名猜测待清理文件。
    identity = (context.get("host") or {}).get("stage_identity")
    if not identity:
        return {}
    path = Path(args["path"])
    kept = {"intermediate_removed": False,
            "cleanup_warning": "Final file saved. The intermediate was changed, missing or unavailable for cleanup."}
    if path.parent != Path(context["workspace"]) or not path.name.startswith(".vulcan-work-"):
        return kept
    try:
        if file_identity(path) != identity:
            return kept
        if preserve_formulas:
            return {"intermediate_removed": False, "recovery_path": str(path),
                    "cleanup_warning": "Workbook formulas or sheets changed. Keep this edited workbook for recovery or retry."}
    except (OSError, ValueError):
        return kept
    return remove_owned(path, identity, kept)


def remove_owned(path, identity, kept):
    try:
        # Windows must inherit DSH's workspace ACL for the restricted worker token.
        # Windows 需继承 DSH 工作区的访问控制，受限进程才能在目录内操作。
        folder = path.parent / f".vulcan-work-{uuid4().hex}"
        folder.mkdir(mode=0o777 if name == "nt" else 0o700)
    except (OSError, ValueError):
        return kept

    # Claim the directory entry first. POSIX rename changes ctime, so compare the other
    # identity fields again under the private name. Never overwrite a concurrent save.
    # 先隔离目录项。POSIX 重命名会改变 ctime，隔离后复核其余字段，恢复时也不能覆盖并发保存。
    claimed = folder / path.name
    try:
        try:
            rename(path, claimed)
        except OSError:
            return kept
        try:
            if file_identity(claimed).rsplit(":", 1)[0] == identity.rsplit(":", 1)[0]:
                claimed.unlink()
                return {"intermediate_removed": True}
        except (OSError, ValueError):
            pass
        try:
            if name == "nt":
                rename(claimed, path)
            else:
                link(claimed, path, follow_symlinks=False)
                claimed.unlink()
        except OSError:
            return {**kept, "recovery_path": str(claimed)}
        return {**kept, "recovery_path": str(path)}
    finally:
        try:
            folder.rmdir()
        except OSError:
            pass


def new_destination(raw_path: str, extension: str) -> Path:
    # This skill writes only full local paths in an existing output directory.
    # 本技能仅写入已有目录中的本地绝对路径。
    destination = Path(raw_path)
    if not destination.is_absolute() or destination.suffix.lower() != extension or not destination.parent.is_dir():
        raise ValueError(f"Provide an absolute output path ending in {extension} in an existing directory.")
    if os_path.lexists(destination):
        raise FileExistsError(f"Output file already exists: {destination}")
    return destination


@contextmanager
def stage_file(destination: Path, extension: str, generate: Callable[[BinaryIO], object]):
    # Keep the temporary file on the destination volume so publication is atomic.
    # 将临时文件放在目标卷上，确保发布操作具有原子性。
    temporary = NamedTemporaryFile(mode="w+b", prefix=".vulcan-work-", suffix=".tmp",
                                   dir=destination.parent, delete=False)
    try:
        with temporary:
            generate(temporary)
            # Enforce the same size budget used by the read tools.
            # 使用与读取工具相同的文件大小上限。
            size = temporary.seek(0, 2)
            if not 0 < size <= MAX_INPUT_BYTES:
                raise ValueError("Generated file is empty or exceeds the 32 MiB output limit.")
            temporary.flush()
            # The read tools also check expanded Office size, so generated ZIPs must pass it before publication.
            # 读取工具也会检查 Office 解压大小，因此发布前生成的 ZIP 必须通过相同校验。
            if extension in {".docx", ".odt", ".xlsx", ".ods", ".pptx", ".odp"}:
                with ZipFile(temporary) as archive:
                    validate_expanded_size(archive, extension)
            fsync(temporary.fileno())
        yield temporary.name, size
    finally:
        Path(temporary.name).unlink(missing_ok=True)


def write_new_files(files: list[tuple[str, Callable[[BinaryIO], object]]], extension: str) -> list[dict]:
    destinations = [new_destination(path, extension) for path, _ in files]
    if len(set(destinations)) != len(destinations):
        raise ValueError("Output paths must be distinct.")
    # Finish generation and validation for the set before publishing any individual file.
    # 先完整生成并校验整组文件，每个文件独占发布。
    with ExitStack() as stack:
        staged = [stack.enter_context(stage_file(destination, extension, generate))
                  for destination, (_, generate) in zip(destinations, files, strict=True)]
        results = []
        # A late collision must not strand an incomplete batch. Capture identity
        # before publication so a concurrent replacement can never become ours.
        # 发布前记录本批文件身份，发生冲突时只撤回自己且未被修改的成品。
        receipts = [file_identity(Path(src)) for src, _ in staged] if len(staged) > 1 else []
        for destination, (source, size) in zip(destinations, staged, strict=True):
            try:
                if name == "nt":
                    rename(source, destination)
                else:
                    link(source, destination)
            except OSError as error:
                retained = []
                for previous, identity in zip(destinations[:len(results)], receipts):
                    try:
                        if file_identity(previous).rsplit(":", 1)[0] != identity.rsplit(":", 1)[0]:
                            retained.append(str(previous))
                            continue
                        status = remove_owned(previous, identity, {})
                        if not status.get("intermediate_removed"):
                            retained.append(status.get("recovery_path", str(previous)))
                    except (OSError, ValueError):
                        retained.append(str(previous))
                message = f"Output file already exists: {destination}" if isinstance(error, FileExistsError) else str(error)
                if retained:
                    message += f". Not rolled back, check before retrying: {retained}"
                raise type(error)(message) from error
            results.append({"output_path": str(destination), "size_bytes": size})
        return results


def write_new_file(raw_path: str, extension: str, generate: Callable[[BinaryIO], object]) -> dict:
    return write_new_files([(raw_path, generate)], extension)[0]
