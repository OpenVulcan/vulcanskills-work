"""Publish newly generated office files without replacing an existing path.
发布新生成的办公文件，并保护已有路径。
"""

from collections.abc import Callable
from contextlib import ExitStack, contextmanager
from os import fsync, link, name, path as os_path, rename
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import BinaryIO
from zipfile import ZipFile

from work.local_files import MAX_INPUT_BYTES, validate_expanded_size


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
        for destination, (source, size) in zip(destinations, staged, strict=True):
            try:
                if name == "nt":
                    rename(source, destination)
                else:
                    link(source, destination)
            except FileExistsError as error:
                raise FileExistsError(f"Output file already exists: {destination}") from error
            results.append({"output_path": str(destination), "size_bytes": size})
        return results


def write_new_file(raw_path: str, extension: str, generate: Callable[[BinaryIO], object]) -> dict:
    return write_new_files([(raw_path, generate)], extension)[0]
