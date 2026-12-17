#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""公共安全网络与 Zip 解压工具。

统一提供：
- ``safe_url``：URL 路径与查询段安全百分号编码（保留已编码序列）；
- ``assert_safe_public_url``：强制 http/https 并阻断内网/回环/链路本地/元数据/非公网 IP；
- ``safe_http_get`` / ``safe_http_download``：每跳重定向校验、gzip/deflate 流式解压、
  硬字节上限、仅对 429/5xx/网络瞬态异常重试；
- ``safe_zip_check_total`` / ``safe_zip_read``：防 Zip 炸弹（单条目上限、总解压上限、压缩比检查）。
"""
from __future__ import annotations

import ipaddress
import os
import socket
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile
import zlib

import safeio

DEFAULT_UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36"
)

MAX_REDIRECTS = 8
DEFAULT_MAX_HTML_BYTES = 15 * 1024 * 1024
DEFAULT_MAX_IMAGE_BYTES = 25 * 1024 * 1024
DEFAULT_MAX_BINARY_BYTES = 150 * 1024 * 1024
DEFAULT_MAX_ZIP_ENTRY_BYTES = 150 * 1024 * 1024
DEFAULT_MAX_ZIP_TOTAL_BYTES = 300 * 1024 * 1024
DEFAULT_MAX_ZIP_ENTRIES = 5000
DEFAULT_MAX_ZIP_RATIO = 150.0


class NetworkSecurityError(ValueError):
    """不安全的 URL 协议、目标地址或响应超限。"""


class ZipSecurityError(ValueError):
    """Zip 归档触发防炸弹阈值或非法结构。"""


def safe_url(url: str) -> str:
    """对 URL 路径与查询段中的非 ASCII/空格字符做百分号编码。"""
    p = urllib.parse.urlsplit(str(url).strip())
    path = urllib.parse.quote(p.path, safe="/:@!$&'()*+,;=-._~%")
    query = urllib.parse.quote(p.query, safe="=&/:@!$'()*+,;?-._~%")
    return urllib.parse.urlunsplit((p.scheme, p.netloc, path, query, ""))


def _is_forbidden_ip(ip_obj: ipaddress.IPv4Address | ipaddress.IPv6Address) -> bool:
    if isinstance(ip_obj, ipaddress.IPv6Address) and ip_obj.ipv4_mapped is not None:
        ip_obj = ip_obj.ipv4_mapped
    return (
        ip_obj.is_private
        or ip_obj.is_loopback
        or ip_obj.is_link_local
        or ip_obj.is_multicast
        or ip_obj.is_reserved
        or ip_obj.is_unspecified
        or (not ip_obj.is_global)
    )


def assert_safe_public_url(url: str, *, allow_private: bool = False) -> str:
    """校验 URL 仅限 http/https 且解析结果均为公网 IP（防 SSRF/file:// 读取）。"""
    target = safe_url(url)
    parsed = urllib.parse.urlsplit(target)
    scheme = (parsed.scheme or "").lower()
    if scheme not in ("http", "https"):
        raise NetworkSecurityError(f"仅允许 http/https 协议，拒绝：{scheme or '<empty>'!r}")
    host = parsed.hostname
    if not host:
        raise NetworkSecurityError(f"URL 缺少主机名：{url!r}")
    if parsed.username or parsed.password:
        raise NetworkSecurityError("拒绝携带内嵌凭据的 URL")

    if allow_private:
        return target

    host_l = host.lower().rstrip(".")
    if host_l in ("localhost", "localhost.localdomain") or host_l.endswith(".local") or host_l.endswith(".internal"):
        raise NetworkSecurityError(f"拒绝本地或内网域名：{host!r}")

    try:
        ip_lit = ipaddress.ip_address(host)
    except ValueError:
        ip_lit = None

    if ip_lit is not None:
        if _is_forbidden_ip(ip_lit):
            raise NetworkSecurityError(f"拒绝非公网 IP 地址：{host!r}")
        return target

    try:
        port = parsed.port or (443 if scheme == "https" else 80)
    except ValueError as exc:
        raise NetworkSecurityError(f"URL 端口非法：{exc}") from exc

    try:
        infos = socket.getaddrinfo(host, port, type=socket.SOCK_STREAM)
    except OSError as exc:
        raise urllib.error.URLError(f"DNS 解析失败 ({host}): {exc}") from exc

    if not infos:
        raise NetworkSecurityError(f"无法解析主机地址：{host!r}")

    for info in infos:
        sockaddr = info[4]
        if not sockaddr:
            continue
        raw_ip = str(sockaddr[0]).split("%", 1)[0]
        try:
            ip_obj = ipaddress.ip_address(raw_ip)
        except ValueError:
            continue
        if _is_forbidden_ip(ip_obj):
            raise NetworkSecurityError(f"域名 {host!r} 解析到受限地址 {raw_ip}")

    return target


class _SafeRedirectHandler(urllib.request.HTTPRedirectHandler):
    def __init__(self, *, allow_private: bool = False, max_redirects: int = MAX_REDIRECTS) -> None:
        super().__init__()
        self.allow_private = allow_private
        self.max_redirects = max_redirects
        self._count = 0

    def redirect_request(self, req, fp, code, msg, headers, newurl):
        self._count += 1
        if self._count > self.max_redirects:
            raise NetworkSecurityError(f"重定向次数超过上限 ({self.max_redirects})")
        abs_next = urllib.parse.urljoin(req.full_url, newurl)
        validated = assert_safe_public_url(abs_next, allow_private=self.allow_private)
        return super().redirect_request(req, fp, code, msg, headers, validated)


def _read_bounded_stream(resp, *, max_bytes: int | None, chunk_size: int = 65536) -> bytes:
    """流式读取响应并支持 gzip/deflate 解压，严格执行字节上限（防压缩炸弹）。"""
    enc = (resp.headers.get("Content-Encoding") or "").strip().lower()
    decompressor = None
    if "gzip" in enc:
        decompressor = zlib.decompressobj(16 + zlib.MAX_WBITS)
    elif "deflate" in enc:
        decompressor = zlib.decompressobj()

    out = bytearray()
    raw_read = 0
    while True:
        chunk = resp.read(chunk_size)
        if not chunk:
            break
        raw_read += len(chunk)
        if max_bytes is not None and raw_read > max_bytes * 2 and decompressor is None:
            raise NetworkSecurityError(f"响应大小超过上限 {max_bytes} 字节")
        if decompressor is not None:
            piece = decompressor.decompress(chunk, (max_bytes - len(out) + 1) if max_bytes is not None else 0)
            out.extend(piece)
            if max_bytes is not None and (len(out) > max_bytes or decompressor.unconsumed_tail):
                raise NetworkSecurityError(f"解压后响应超过上限 {max_bytes} 字节")
        else:
            out.extend(chunk)
            if max_bytes is not None and len(out) > max_bytes:
                raise NetworkSecurityError(f"响应大小超过上限 {max_bytes} 字节")
    if decompressor is not None:
        tail = decompressor.flush()
        out.extend(tail)
        if max_bytes is not None and len(out) > max_bytes:
            raise NetworkSecurityError(f"解压后响应超过上限 {max_bytes} 字节")
    return bytes(out)


def safe_http_get(
    url: str,
    *,
    headers: dict[str, str] | None = None,
    timeout: int = 25,
    tries: int = 3,
    max_bytes: int | None = DEFAULT_MAX_BINARY_BYTES,
    allow_private: bool = False,
) -> tuple[bytes, str, dict[str, str]]:
    """带 SSRF/重定向校验、gzip 支持、字节上限与退避重试的 HTTP GET。"""
    target = assert_safe_public_url(url, allow_private=allow_private)
    req_headers = {
        "User-Agent": DEFAULT_UA,
        "Accept-Encoding": "gzip, deflate",
    }
    if headers:
        req_headers.update(headers)

    last_exc: Exception | None = None
    for attempt in range(max(1, int(tries))):
        opener = urllib.request.build_opener(
            _SafeRedirectHandler(allow_private=allow_private, max_redirects=MAX_REDIRECTS)
        )
        req = urllib.request.Request(target, headers=req_headers)
        try:
            with opener.open(req, timeout=timeout) as resp:
                data = _read_bounded_stream(resp, max_bytes=max_bytes)
                resp_headers = {k.lower(): v for k, v in resp.headers.items()}
                return data, resp.geturl(), resp_headers
        except NetworkSecurityError:
            raise
        except urllib.error.HTTPError as exc:
            last_exc = exc
            if exc.code in (400, 401, 403, 404, 405, 410, 422):
                raise
            if attempt + 1 < tries:
                retry_after = exc.headers.get("Retry-After") if exc.headers else None
                wait = 1.5 * (attempt + 1)
                if retry_after and retry_after.isdigit():
                    wait = min(10.0, max(1.0, float(retry_after)))
                time.sleep(wait)
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
            if attempt + 1 < tries:
                time.sleep(1.5 * (attempt + 1))
    assert last_exc is not None
    raise last_exc


def safe_http_download(
    url: str,
    dst_path: str,
    *,
    headers: dict[str, str] | None = None,
    timeout: int = 60,
    tries: int = 3,
    max_bytes: int = DEFAULT_MAX_BINARY_BYTES,
    allow_private: bool = False,
) -> tuple[int, str]:
    """流式安全下载到目标文件（同目录临时文件 + Windows 锁重试原子替换）。"""
    target = assert_safe_public_url(url, allow_private=allow_private)
    req_headers = {
        "User-Agent": DEFAULT_UA,
        "Accept-Encoding": "identity",
    }
    if headers:
        req_headers.update(headers)

    dst_abs = os.path.abspath(dst_path)
    parent = os.path.dirname(dst_abs)
    os.makedirs(parent, exist_ok=True)

    last_exc: Exception | None = None
    for attempt in range(max(1, int(tries))):
        opener = urllib.request.build_opener(
            _SafeRedirectHandler(allow_private=allow_private, max_redirects=MAX_REDIRECTS)
        )
        req = urllib.request.Request(target, headers=req_headers)
        fd, tmp_path = tempfile.mkstemp(prefix=os.path.basename(dst_abs) + ".", suffix=".dl.tmp", dir=parent)
        try:
            total = 0
            final_url = target
            with os.fdopen(fd, "wb") as out_fh:
                fd = -1
                with opener.open(req, timeout=timeout) as resp:
                    final_url = resp.geturl()
                    while True:
                        chunk = resp.read(65536)
                        if not chunk:
                            break
                        total += len(chunk)
                        if total > max_bytes:
                            raise NetworkSecurityError(f"下载大小超过上限 {max_bytes} 字节")
                        out_fh.write(chunk)
                out_fh.flush()
            safeio._replace_with_retry(tmp_path, dst_abs)
            return total, final_url
        except NetworkSecurityError:
            if fd >= 0:
                try:
                    os.close(fd)
                except OSError:
                    pass
            safeio._remove_quietly(tmp_path)
            raise
        except urllib.error.HTTPError as exc:
            if fd >= 0:
                try:
                    os.close(fd)
                except OSError:
                    pass
            safeio._remove_quietly(tmp_path)
            last_exc = exc
            if exc.code in (400, 401, 403, 404, 405, 410, 422):
                raise
            if attempt + 1 < tries:
                time.sleep(1.5 * (attempt + 1))
        except Exception as exc:  # noqa: BLE001
            if fd >= 0:
                try:
                    os.close(fd)
                except OSError:
                    pass
            safeio._remove_quietly(tmp_path)
            last_exc = exc
            if attempt + 1 < tries:
                time.sleep(1.5 * (attempt + 1))
    assert last_exc is not None
    raise last_exc


def safe_zip_check_total(
    zf: zipfile.ZipFile,
    *,
    max_total_bytes: int = DEFAULT_MAX_ZIP_TOTAL_BYTES,
    max_entries: int = DEFAULT_MAX_ZIP_ENTRIES,
    max_ratio: float = DEFAULT_MAX_ZIP_RATIO,
) -> None:
    """检查 Zip 归档总条目数、总解压字节与极端压缩比（防 Zip 炸弹）。"""
    infos = zf.infolist()
    if len(infos) > max_entries:
        raise ZipSecurityError(f"Zip 条目过多：{len(infos)} > {max_entries}")
    total_uncompressed = 0
    for info in infos:
        if info.file_size < 0:
            raise ZipSecurityError(f"Zip 条目大小非法：{info.filename}")
        total_uncompressed += info.file_size
        if total_uncompressed > max_total_bytes:
            raise ZipSecurityError(f"Zip 解压总大小超过上限：{total_uncompressed} > {max_total_bytes}")
        if info.file_size > 1024 * 1024 and info.compress_size > 0:
            ratio = info.file_size / float(info.compress_size)
            if ratio > max_ratio:
                raise ZipSecurityError(
                    f"Zip 条目 {info.filename} 压缩比异常 ({ratio:.1f}x > {max_ratio}x)"
                )


def safe_zip_read(
    zf: zipfile.ZipFile,
    member: zipfile.ZipInfo | str,
    *,
    max_entry_bytes: int = DEFAULT_MAX_ZIP_ENTRY_BYTES,
    max_ratio: float = DEFAULT_MAX_ZIP_RATIO,
) -> bytes:
    """流式读取单个 Zip 条目并强制实际解压字节上限（防止伪造中央目录大小）。"""
    info = member if isinstance(member, zipfile.ZipInfo) else zf.getinfo(member)
    if info.file_size > max_entry_bytes:
        raise ZipSecurityError(f"Zip 条目 {info.filename} 声明大小超限：{info.file_size} > {max_entry_bytes}")
    if info.file_size > 1024 * 1024 and info.compress_size > 0:
        ratio = info.file_size / float(info.compress_size)
        if ratio > max_ratio:
            raise ZipSecurityError(
                f"Zip 条目 {info.filename} 压缩比异常 ({ratio:.1f}x > {max_ratio}x)"
            )
    buf = bytearray()
    with zf.open(info, "r") as fh:
        while True:
            chunk = fh.read(65536)
            if not chunk:
                break
            buf.extend(chunk)
            if len(buf) > max_entry_bytes:
                raise ZipSecurityError(f"Zip 条目 {info.filename} 实际解压大小超过上限 {max_entry_bytes}")
    return bytes(buf)
