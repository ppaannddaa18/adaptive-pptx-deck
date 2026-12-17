"""写入安全工具：路径身份判定与成组原子提交。

本模块只依赖标准库，供 adaptive-pptx-deck 的全部写出入口共用：

- ``same_path`` / ``require_distinct``：写入前确认「两个路径是否同一文件」；
- ``atomic_write_json``：单文件 JSON 原子写（同卷临时文件 + 读回校验 + ``os.replace``）；
- ``commit_files``：多文件成组提交（暂存 → 校验 → 备份 → 逐个替换；失败整组回滚）。

调用约定见 ``references/pitfalls.md`` 与红线 1。
本模块不打印进度，也不调用 ``sys.exit``：库函数只抛异常，退出码由各 CLI 决定。
"""

from __future__ import annotations

import hashlib
import json
import os
import tempfile
import time
from collections.abc import Iterable, Mapping

__all__ = [
    "SafeIOError",
    "PathConflictError",
    "CommitError",
    "same_path",
    "require_distinct",
    "atomic_write_json",
    "commit_files",
]

_CHUNK = 1024 * 1024

# ``os.replace`` 在 Windows 上遇到短暂占用的重试策略（R1）：总尝试 3 次，
# 退避 0.3s、0.6s；只认 WinError 5/32/33（拒绝访问、共享冲突、锁冲突）。
_REPLACE_ATTEMPTS = 3
_REPLACE_BACKOFFS = (0.3, 0.6)
_REPLACE_RETRY_WINERRORS = frozenset({5, 32, 33})


class SafeIOError(RuntimeError):
    """写入安全相关错误的基类。"""


class PathConflictError(SafeIOError):
    """两个路径指向同一文件，或无法确认二者不同。"""


class CommitError(SafeIOError):
    """成组提交失败（暂存、校验、备份或替换阶段），且已尝试回滚。"""


# ---------------------------------------------------------------- 路径身份


def _as_path(path) -> str:
    """把 str / os.PathLike 转成绝对路径字符串；空路径和 bytes 一律拒绝。"""
    try:
        text = os.fspath(path)
    except TypeError as exc:
        raise TypeError(f"路径必须是 str 或 os.PathLike：{path!r}") from exc
    if isinstance(text, bytes):
        raise TypeError(f"路径不能是 bytes：{path!r}")
    if not text or not str(text).strip():
        raise ValueError("路径不能为空")
    return os.path.abspath(os.path.expanduser(text))


def _canonical(path) -> str:
    """返回用于比较的规范形式。

    目标存在时用 ``normcase(realpath(目标))``；目标不存在时，先对「最长的已存在
    前缀」做 realpath（可解析 Windows 8.3 短名、junction、符号链接），再拼回缺失
    的尾段并统一 normcase（大小写不敏感）。这样即使输出文件还没创建，也能与
    已存在的输入文件正确比较。
    """
    absolute = _as_path(path)
    if os.path.exists(absolute):
        return os.path.normcase(os.path.realpath(absolute))
    missing: list[str] = []
    current = absolute
    while current and not os.path.exists(current):
        parent = os.path.dirname(current)
        if parent == current:  # 到达盘符根（Windows）或 "/"（POSIX）
            break
        missing.append(os.path.basename(current))
        current = parent
    base = os.path.normcase(os.path.realpath(current)) if current else os.path.normcase(absolute)
    for part in reversed(missing):
        base = os.path.join(base, part)
    return os.path.normcase(base)


def same_path(a, b) -> bool:
    """判断两个路径是否指向同一个文件（或同一个尚不存在的目标路径）。

    判定顺序：

    1. 规范形式相同（``normcase(realpath)``）→ ``True``；
    2. 两者都存在时再用 ``os.path.samefile`` 兜底（硬链接、目录 junction）；
    3. 任一目标不存在时，按「已存在前缀的 realpath + 缺失尾段」比较，
       Windows 大小写差异、8.3 短名、父目录 junction 都能识别。

    无法解析路径时抛 ``OSError``；调用方应把它当作「无法确认」并阻断写入，
    不要吞掉。
    """
    if _canonical(a) == _canonical(b):
        return True
    path_a, path_b = _as_path(a), _as_path(b)
    if os.path.exists(path_a) and os.path.exists(path_b):
        return os.path.samefile(path_a, path_b)
    return False


def require_distinct(pairs: Iterable[tuple[object, object]], *, context: str = "") -> None:
    """成对检查路径互不相同；任一冲突或无法确认即抛 ``PathConflictError``。

    参数
    ----
    pairs:
        可迭代的 ``(a, b)`` 二元组，元素为 str 或 ``os.PathLike``。
    context:
        出错信息前缀，例如 ``"build_deck --out"``。

    调用约定
    --------
    - 在所有写入口解析完参数、开始任何写入（含 ``makedirs`` 之外的落盘）之前调用；
    - 一次传入本次运行会同时读写的全部关键路径对，不要只比较字符串；
    - 函数会收集全部冲突后一次性报错，便于一次看清所有问题；
    - 不做任何自动改名或「聪明」的规避，冲突就是错误。
    """
    conflicts: list[str] = []
    inconclusive: list[str] = []
    for pair in pairs:
        if not isinstance(pair, (tuple, list)) or len(pair) != 2:
            raise TypeError(f"require_distinct 只接受 (a, b) 二元组：{pair!r}")
        first, second = pair
        try:
            if same_path(first, second):
                conflicts.append(f"{first} 与 {second} 指向同一文件")
        except OSError as exc:
            inconclusive.append(f"{first} 与 {second} 无法确认是否同一文件：{exc}")
    if conflicts or inconclusive:
        prefix = f"{context}：" if context else ""
        raise PathConflictError(prefix + "；".join(conflicts + inconclusive))


# ---------------------------------------------------------------- 内容编码与校验


def _encode_payload(payload) -> tuple[bytes, bool]:
    """把待写内容编码为字节；返回 ``(bytes, is_json)``。

    约定：

    - ``bytes`` / ``bytearray`` / ``memoryview``：原样写入；
    - ``str``：按 UTF-8 写入（调用方明确知道自己在写文本）；
    - ``dict`` / ``list`` / ``tuple``：按 UTF-8 JSON 写入（``ensure_ascii=False``，
      缩进 2，末尾换行）；
    - 其他类型：抛 ``CommitError``，不做隐式 ``str()``。
    """
    if isinstance(payload, (bytes, bytearray, memoryview)):
        return bytes(payload), False
    if isinstance(payload, str):
        return payload.encode("utf-8"), False
    if isinstance(payload, (dict, list, tuple)):
        try:
            text = json.dumps(payload, ensure_ascii=False, indent=2, allow_nan=False)
        except (TypeError, ValueError) as exc:
            raise CommitError(f"JSON 序列化失败：{exc}") from exc
        return (text + "\n").encode("utf-8"), True
    raise CommitError(
        f"不支持的内容类型：{type(payload).__name__}；"
        "只接受 bytes/str/dict/list/tuple")


def _write_temp(target: str, data: bytes, *, tag: str = ".tmp") -> str:
    """在目标同目录（同卷）写临时文件并 fsync；返回临时文件路径。"""
    parent = os.path.dirname(os.path.abspath(target))
    os.makedirs(parent, exist_ok=True)
    fd, temp_path = tempfile.mkstemp(
        prefix=os.path.basename(target) + ".", suffix=tag, dir=parent)
    try:
        try:
            handle = os.fdopen(fd, "wb")
        except BaseException:
            try:
                os.close(fd)
            except OSError:
                pass
            raise
        with handle:
            handle.write(data)
            handle.flush()
            os.fsync(handle.fileno())
    except BaseException:
        _remove_quietly(temp_path)
        raise
    return temp_path


def _verify_written(path: str, expected: bytes, is_json: bool) -> None:
    """读回临时文件，按字节比对；JSON 内容再解析一次确认可被消费。"""
    try:
        with open(path, "rb") as handle:
            actual = handle.read()
    except OSError as exc:
        raise CommitError(f"临时文件读回失败：{path}：{exc}") from exc
    if actual != expected:
        raise CommitError(f"临时文件内容校验失败（字节不一致）：{path}")
    if is_json:
        try:
            json.loads(actual.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise CommitError(f"临时文件不是合法 JSON：{path}：{exc}") from exc


def _digest_file(path: str) -> bytes:
    """返回文件内容的 SHA-256 摘要。"""
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(_CHUNK), b""):
            digest.update(chunk)
    return digest.digest()


def _remove_quietly(path: str) -> None:
    """删除临时文件；失败只忽略这一条清理动作（不影响原始异常）。"""
    try:
        os.remove(path)
    except OSError:
        pass


def _validate_backup_suffix(suffix: str) -> None:
    """备份后缀必须是非空、不含路径分隔符的普通字符串。"""
    if not isinstance(suffix, str) or not suffix:
        raise CommitError("backup_suffix 必须是非空字符串")
    if os.sep in suffix or (os.altsep and os.altsep in suffix):
        raise CommitError(f"backup_suffix 不能包含路径分隔符：{suffix!r}")
    if suffix in (".", "..") or "\x00" in suffix:
        raise CommitError(f"backup_suffix 非法：{suffix!r}")


def _replace_with_retry(temp_path: str, target: str) -> None:
    """用 ``os.replace`` 替换目标；只对 Windows 文件占用做有限重试。

    重试判定完全基于 ``os.replace`` 抛出的 ``OSError.winerror``：

    - 仅有 ``winerror ∈ {5, 32, 33}``（拒绝访问、共享冲突、锁冲突）才重试，
      最多尝试 3 次，退避 0.3s、0.6s；
    - ``PermissionError`` 类名、``errno=EACCES`` 或错误文字都不是重试依据，
      ``winerror`` 缺失或不匹配时立即上抛；
    - 重试沿用同一个临时文件与目标，不会重新写临时文件、也不会重新备份。

    调用方只在函数正常返回后标记 ``committed=True``，因此重试期间目标仍是旧值。
    """
    for attempt in range(_REPLACE_ATTEMPTS):
        try:
            os.replace(temp_path, target)
            return
        except OSError as exc:
            if getattr(exc, "winerror", None) not in _REPLACE_RETRY_WINERRORS:
                raise
            if attempt + 1 >= _REPLACE_ATTEMPTS:
                raise
            time.sleep(_REPLACE_BACKOFFS[attempt])


def _copy_verified(source: str, destination: str) -> None:
    """把 source 复制到 destination（同目录临时文件 + 落盘回读摘要校验 + os.replace）。"""
    parent = os.path.dirname(os.path.abspath(destination))
    os.makedirs(parent, exist_ok=True)
    source_digest = hashlib.sha256()
    with open(source, "rb") as source_handle:
        fd, temp_path = tempfile.mkstemp(
            prefix=os.path.basename(destination) + ".", suffix=".copy.tmp", dir=parent)
        try:
            try:
                dest_handle = os.fdopen(fd, "wb")
            except BaseException:
                try:
                    os.close(fd)
                except OSError:
                    pass
                raise
            with dest_handle:
                for chunk in iter(lambda: source_handle.read(_CHUNK), b""):
                    source_digest.update(chunk)
                    dest_handle.write(chunk)
                dest_handle.flush()
                os.fsync(dest_handle.fileno())
            if source_digest.digest() != _digest_file(temp_path):
                raise CommitError(f"复制内容校验失败：{source} -> {destination}")
            _replace_with_retry(temp_path, destination)
        except BaseException:
            _remove_quietly(temp_path)
            raise


def _make_backup(target: str, suffix: str) -> str:
    """把已存在的 target 备份为 ``target + suffix``，并校验备份内容。

    命名与复用规则：

    - ``target + suffix`` 不存在：新建该备份；
    - 已存在且内容与当前 target 一致：复用（幂等重跑不重复复制）；
    - 已存在但内容不同：顺延为 ``target + suffix + ".1"``、``".2"``……，
      保留旧备份，绝不覆盖。
    """
    backup = target + suffix
    index = 0
    target_digest: bytes | None = None
    while True:
        candidate = backup if index == 0 else f"{backup}.{index}"
        if not os.path.exists(candidate):
            _copy_verified(target, candidate)
            return candidate
        if os.path.isdir(candidate):
            index += 1
            if index > 999:
                raise CommitError(f"备份顺延超过 999 个，请清理旧备份：{backup}.*")
            continue
        if target_digest is None:
            target_digest = _digest_file(target)
        if _digest_file(candidate) == target_digest:
            return candidate
        index += 1
        if index > 999:
            raise CommitError(f"备份顺延超过 999 个，请清理旧备份：{backup}.*")


# ---------------------------------------------------------------- 单文件原子写


def atomic_write_json(path, data, *, backup_suffix: str | None = None) -> str | None:
    """把 ``data`` 以 JSON 原子写入 ``path``。

    步骤：同目录临时文件 → fsync → 读回字节比对 + JSON 解析校验 → ``os.replace``。
    ``backup_suffix`` 非空且目标已存在时，先按 ``target + backup_suffix`` 备份
    （同样校验；同名备份内容一致则复用，内容不同则顺延 ``.1``、``.2``……）。
    返回实际备份路径；未备份时返回 ``None``。

    顶层只接受 ``dict`` / ``list``：JSON 产物应是对象或数组，避免把标量误当配置。
    """
    if not isinstance(data, (dict, list)):
        raise CommitError("atomic_write_json 只接受 dict/list 作为顶层 JSON 值")
    if backup_suffix is not None:
        _validate_backup_suffix(backup_suffix)
    target = _as_path(path)
    encoded, is_json = _encode_payload(data)
    temp_path = _write_temp(target, encoded)
    backup: str | None = None
    try:
        _verify_written(temp_path, encoded, is_json)
        if backup_suffix and os.path.exists(target):
            backup = _make_backup(target, backup_suffix)
        _replace_with_retry(temp_path, target)
    except BaseException:
        _remove_quietly(temp_path)
        raise
    return backup


# ---------------------------------------------------------------- 成组提交


def commit_files(mapping: Mapping[object, object], backup_suffix: str | None = ".bak") -> list[str]:
    """把 ``mapping``（目标路径 → 内容）作为一组原子提交。

    内容类型见 :func:`_encode_payload`：``bytes`` 原样、``str`` UTF-8、
    ``dict``/``list``/``tuple`` 写 JSON。典型用法是 deck 与 spec/清单一起提交，
    避免出现「deck 已换、spec 还是旧的」的半提交状态。

    执行顺序：

    1. 检查所有目标路径互不相同（``same_path``），并逐个写同目录临时文件、读回校验；
    2. 对已存在的目标做 ``target + backup_suffix`` 备份并校验；同名备份内容一致则
       复用，内容不同则顺延 ``.1``、``.2``……（保留旧备份，绝不覆盖）；
    3. 逐个 ``os.replace`` 提交；仅对 ``winerror ∈ {5, 32, 33}`` 的占用错误在
       同一临时文件上重试（总 3 次，退避 0.3s、0.6s），备份只建一次；
    4. 任一步失败：已提交的目标用备份恢复（原本不存在的删除），清理所有临时文件，
       抛 ``CommitError``（原始异常挂在 ``__cause__``）；单个目标恢复/清理失败
       不会中断其余目标，错误信息区分「已回滚」与「回滚不完整」并列出未恢复的
       路径和残留临时文件。

    返回本次新建或复用的备份路径列表（按 ``mapping`` 顺序）。
    """
    if not isinstance(mapping, Mapping) or not mapping:
        raise CommitError("commit_files 需要非空的 {路径: 内容} 映射")
    if backup_suffix is not None:
        _validate_backup_suffix(backup_suffix)

    items: list[dict] = []
    seen: list[str] = []
    for raw_target, payload in mapping.items():
        target = _as_path(raw_target)
        for previous in seen:
            try:
                is_same = same_path(previous, target)
            except OSError as exc:
                raise PathConflictError(
                    f"commit_files 无法确认目标是否同一文件：{previous} 与 {target}：{exc}"
                ) from exc
            if is_same:
                raise PathConflictError(
                    f"commit_files 的目标重复：{previous} 与 {target} 指向同一文件")
        seen.append(target)
        encoded, is_json = _encode_payload(payload)
        items.append({
            "path": target,
            "data": encoded,
            "is_json": is_json,
            "existed": False,
            "backup": None,
            "committed": False,
        })

    if backup_suffix is not None:
        for item in items:
            backup_path = item["path"] + backup_suffix
            for other in items:
                try:
                    if same_path(backup_path, other["path"]):
                        raise PathConflictError(
                            f"commit_files 备份路径与另一提交目标冲突：{backup_path}"
                        )
                except OSError as exc:
                    raise PathConflictError(
                        f"commit_files 无法确认备份路径是否冲突：{backup_path}：{exc}"
                    ) from exc

    temps: list[str] = []
    try:
        for item in items:
            temp_path = _write_temp(item["path"], item["data"])
            temps.append(temp_path)
            _verify_written(temp_path, item["data"], item["is_json"])

        backups: list[str] = []
        if backup_suffix is not None:
            for item in items:
                if os.path.exists(item["path"]):
                    item["existed"] = True
                    item["backup"] = _make_backup(item["path"], backup_suffix)
                    backups.append(item["backup"])
        else:
            for item in items:
                if os.path.exists(item["path"]):
                    item["existed"] = True

        for item, temp_path in zip(items, temps):
            _replace_with_retry(temp_path, item["path"])
            item["committed"] = True
        temps.clear()
        return backups
    except BaseException as exc:
        rollback_errors: list[str] = []
        cleanup_errors: list[str] = []
        for item in reversed(items):
            if not item["committed"]:
                continue
            try:
                if item["backup"]:
                    _copy_verified(item["backup"], item["path"])
                elif not item["existed"]:
                    os.remove(item["path"])
            except (OSError, CommitError) as rollback_exc:
                # 单个目标恢复失败不能中断其余目标：继续收集，最后一次性报告。
                rollback_errors.append(f"{item['path']}：{rollback_exc}")
        for temp_path in temps:
            if not os.path.exists(temp_path):
                continue
            try:
                os.remove(temp_path)
            except (OSError, CommitError) as cleanup_exc:
                cleanup_errors.append(f"{temp_path}：{cleanup_exc}")
        if rollback_errors or cleanup_errors:
            details: list[str] = []
            if rollback_errors:
                details.append("未恢复：" + "；".join(rollback_errors))
            if cleanup_errors:
                details.append("残留临时文件：" + "；".join(cleanup_errors))
            raise CommitError(
                "成组提交失败，回滚不完整；" + "；".join(details)
            ) from exc
        if not isinstance(exc, Exception):
            raise
        if isinstance(exc, CommitError):
            raise
        raise CommitError(f"成组提交失败，已回滚：{exc}") from exc
