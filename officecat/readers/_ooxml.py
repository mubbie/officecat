"""Safe OOXML ZIP inspection, bounded decompression, and XML streaming."""

from __future__ import annotations

import posixpath
import struct
import xml.etree.ElementTree as ET
import zipfile
import zlib
from collections.abc import Callable, Iterator
from pathlib import Path
from typing import IO

OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

# Conservative safety limits: generous for large real Office files
# (e.g. 1M-row xlsx, 500-slide pptx, 2000-page docx) while blocking bombs.
MAX_ZIP_ENTRIES = 25_000
MAX_XML_PART_BYTES = 100 * 1024 * 1024  # 100 MiB for non-streaming XML parts
MAX_STREAM_PART_BYTES = 4 * 1024 * 1024 * 1024  # 4 GiB hard streaming cap
MAX_TOTAL_XML_BYTES = 512 * 1024 * 1024  # 512 MiB total non-streaming XML budget
RATIO_THRESHOLD_BYTES = 10 * 1024 * 1024  # Apply ratio guard above 10 MiB
MAX_COMPRESSION_RATIO = 100.0  # Whole-tree / non-streamed XML parts
MAX_DOCX_COMPRESSION_RATIO = 350.0  # Streamed word/document.xml (e.g. blank forms)
MAX_STREAM_COMPRESSION_RATIO = 1000.0  # Streamed xlsx worksheets & sharedStrings
MAX_XML_TOKEN_BYTES = 2 * 1024 * 1024  # Max bytes between consecutive '<' chars
MAX_PARSE_XML_ELEMENTS = 500_000  # Max elements for whole-tree parse_xml()
MAX_TOTAL_PARSE_XML_ELEMENTS = 2_000_000  # Cumulative parse_xml() element cap
MAX_UNKNOWN_XML_ELEMENTS = 1_000_000  # Max skipped/unknown elements in streams
MAX_PROLOG_BYTES = 64 * 1024
MAX_XML_DEPTH = 128

_ENC_MARKERS = (
    "EncryptionInfo".encode("utf-16-le"),
    "EncryptedPackage".encode("utf-16-le"),
)
_LEGACY_OLE2_MARKERS: tuple[tuple[bytes, str], ...] = (
    ("WordDocument".encode("utf-16-le"), ".doc"),
    ("Workbook".encode("utf-16-le"), ".xls"),
    ("Book".encode("utf-16-le"), ".xls"),
    ("PowerPoint Document".encode("utf-16-le"), ".ppt"),
)


class EncryptedFileError(Exception):
    """Raised when an Office file is password-protected or encrypted."""


class WrongFormatError(Exception):
    """Raised when the file contents match a different Office format."""

    def __init__(self, detected_ext: str, *, is_legacy: bool = False) -> None:
        super().__init__(detected_ext)
        self.detected_ext = detected_ext
        self.is_legacy = is_legacy


class UnsafeArchiveError(Exception):
    """Raised when an archive violates zip-bomb, DTD, or depth safety limits."""


class InvalidArchiveError(Exception):
    """Raised when an archive is corrupt or lacks required OOXML structure."""


def local_tag(tag: str) -> str:
    """Return the XML local name without Clark namespace prefix."""
    if "}" in tag:
        return tag.rsplit("}", 1)[1]
    return tag


def check_ole2_header(path: Path) -> None:
    """Detect password-protected OLE2 OOXML files and misnamed legacy files."""
    try:
        with path.open("rb") as f:
            header = f.read(512)
            if not header.startswith(OLE2_MAGIC):
                return

            chunks = [header, f.read(128 * 1024)]
            # Also inspect the OLE2 root directory sector if it lies further in.
            if len(header) >= 52:
                sector_shift = struct.unpack_from("<H", header, 30)[0]
                dir_sector = struct.unpack_from("<I", header, 48)[0]
                if 9 <= sector_shift <= 12 and dir_sector < 0xFFFFFFFA:
                    sector_size = 1 << sector_shift
                    offset = (dir_sector + 1) * sector_size
                    if offset > len(chunks[0]) + len(chunks[1]):
                        try:
                            file_size = path.stat().st_size
                            if offset < file_size:
                                f.seek(offset)
                                chunks.append(f.read(64 * 1024))
                        except OSError:
                            pass
    except OSError:
        return

    blob = b"".join(chunks)
    if any(marker in blob for marker in _ENC_MARKERS):
        raise EncryptedFileError("Encrypted OOXML container")

    for marker, legacy_ext in _LEGACY_OLE2_MARKERS:
        if marker in blob:
            raise WrongFormatError(legacy_ext, is_legacy=True)

    raise InvalidArchiveError("OLE2 container is not a valid OOXML file")


def _normalize_zip_path(name: str) -> str:
    return name.replace("\\", "/").lstrip("/")


def _is_xml_member(lower_name: str) -> bool:
    return lower_name.endswith(".xml") or lower_name.endswith(".rels")


def _is_streamable_xml(lower_name: str) -> bool:
    return (
        lower_name.startswith("xl/worksheets/")
        or lower_name == "xl/sharedstrings.xml"
    )


def _max_ratio_for_member(lower_name: str) -> float:
    if _is_streamable_xml(lower_name):
        return MAX_STREAM_COMPRESSION_RATIO
    if lower_name == "word/document.xml":
        return MAX_DOCX_COMPRESSION_RATIO
    return MAX_COMPRESSION_RATIO


class _MismatchedZipMemberStream:
    """Safe bounded reader for ZIP entries whose local/central filenames differ.

    Some spreadsheet writers emit a slightly different filename in the local
    file header than in the authoritative central directory. Python's
    ``zipfile.ZipFile.open`` rejects those entries; this fallback streams the
    payload directly from the central directory metadata while still enforcing
    local header magic, encryption flags, non-overlapping bounds, bounded
    decompression chunks, and CRC-32 verification.
    """

    _LOCAL_HEADER_FMT = "<4sHHHHHIIIHH"
    _LOCAL_HEADER_SIZE = 30
    _READ_CHUNK = 16_384

    def __init__(
        self,
        path: Path,
        info: zipfile.ZipInfo,
        *,
        end_offset: int,
    ) -> None:
        if info.flag_bits & 0x1:
            raise EncryptedFileError("Encrypted ZIP entry")
        if info.flag_bits & 0x20:
            raise InvalidArchiveError("Unsupported compressed patched ZIP entry")
        if info.flag_bits & 0x40:
            raise EncryptedFileError("Encrypted ZIP entry (strong encryption)")
        if info.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
            raise InvalidArchiveError(
                f"Unsupported ZIP compression method: {info.compress_type}"
            )
        if info.compress_size < 0:
            raise InvalidArchiveError("Invalid ZIP compressed size")
        if info.file_size < 0:
            raise InvalidArchiveError("Invalid ZIP uncompressed size")
        if (
            info.compress_type == zipfile.ZIP_STORED
            and info.compress_size != info.file_size
        ):
            raise InvalidArchiveError("Inconsistent stored ZIP entry sizes")

        fp = path.open("rb")
        try:
            fp.seek(info.header_offset)
            raw_hdr = fp.read(self._LOCAL_HEADER_SIZE)
            if len(raw_hdr) != self._LOCAL_HEADER_SIZE:
                raise InvalidArchiveError("Truncated ZIP local file header")
            (
                sig,
                _ver,
                local_flags,
                _comp_method,
                _mtime,
                _mdate,
                _crc,
                _csz,
                _usz,
                fname_len,
                extra_len,
            ) = struct.unpack(self._LOCAL_HEADER_FMT, raw_hdr)
            if sig != b"PK\x03\x04":
                raise InvalidArchiveError("Bad magic number for ZIP local header")
            if local_flags & 0x1:
                raise EncryptedFileError("Encrypted ZIP entry")
            if local_flags & 0x20:
                raise InvalidArchiveError("Unsupported compressed patched ZIP entry")
            if local_flags & 0x40:
                raise EncryptedFileError("Encrypted ZIP entry (strong encryption)")

            data_offset = (
                info.header_offset
                + self._LOCAL_HEADER_SIZE
                + fname_len
                + extra_len
            )
            if data_offset + info.compress_size > end_offset:
                raise InvalidArchiveError("Overlapped ZIP entries")
            fp.seek(data_offset)
        except Exception:
            fp.close()
            raise

        self._fp = fp
        self._info = info
        self._remaining = info.compress_size
        self._bytes_out = 0
        self._crc = 0
        self._done = False
        self._decomp = (
            zlib.decompressobj(-zlib.MAX_WBITS)
            if info.compress_type == zipfile.ZIP_DEFLATED
            else None
        )

    def close(self) -> None:
        self._fp.close()

    def _account_output(self, data: bytes) -> None:
        self._bytes_out += len(data)
        if self._bytes_out > self._info.file_size:
            raise zipfile.BadZipFile(
                f"Decompressed size exceeds declared size for file "
                f"{self._info.filename!r}"
            )
        self._crc = zlib.crc32(data, self._crc)

    def _finalize_crc(self) -> None:
        if not self._done:
            self._done = True
            if self._bytes_out != self._info.file_size:
                raise zipfile.BadZipFile(
                    f"Decompressed size mismatch for file {self._info.filename!r}"
                )
            if (self._crc & 0xFFFFFFFF) != self._info.CRC:
                raise zipfile.BadZipFile(
                    f"Bad CRC-32 for file {self._info.filename!r}"
                )

    def read(self, size: int = -1) -> bytes:
        if self._done:
            return b""
        limit = size if size and size > 0 else 65_536

        if self._decomp is None:
            if self._remaining <= 0:
                self._finalize_crc()
                return b""
            to_read = min(limit, self._remaining)
            data = self._fp.read(to_read)
            if len(data) != to_read:
                raise zipfile.BadZipFile("Truncated ZIP entry data")
            self._remaining -= len(data)
            self._account_output(data)
            if self._remaining == 0:
                self._finalize_crc()
            return data

        # Deflate streaming with bounded output size per call.
        while True:
            read_limit = min(
                limit, max(self._info.file_size - self._bytes_out + 1, 1)
            )
            if self._decomp.unconsumed_tail:
                out = self._decomp.decompress(
                    self._decomp.unconsumed_tail, read_limit
                )
                if out:
                    self._account_output(out)
                    if self._decomp.eof:
                        self._finalize_crc()
                    return out
                if self._decomp.eof:
                    self._finalize_crc()
                    return b""

            if self._remaining > 0 and not self._decomp.eof:
                to_read = min(self._READ_CHUNK, self._remaining)
                raw = self._fp.read(to_read)
                if len(raw) != to_read:
                    raise zipfile.BadZipFile("Truncated ZIP entry data")
                self._remaining -= len(raw)
                out = self._decomp.decompress(raw, read_limit)
                if out:
                    self._account_output(out)
                    if self._decomp.eof:
                        self._finalize_crc()
                    return out
                if self._decomp.eof:
                    self._finalize_crc()
                    return b""
                continue

            tail = self._decomp.flush(read_limit)
            if tail:
                self._account_output(tail)
            if not self._decomp.eof:
                raise zipfile.BadZipFile("Truncated ZIP deflate stream")
            self._finalize_crc()
            return tail


class OoxmlPackage:
    """Validated read-only OOXML ZIP package with safe member access."""

    def __init__(
        self,
        zf: zipfile.ZipFile,
        archive_size: int,
        path: Path | None = None,
    ) -> None:
        self.zf = zf
        self.archive_size = max(archive_size, 1)
        self._archive_size = self.archive_size
        self._path = path
        self._total_nonstream_bytes = 0
        self._total_parse_xml_elements = 0
        self._by_exact: dict[str, zipfile.ZipInfo] = {}
        self._by_lower: dict[str, zipfile.ZipInfo] = {}
        offsets: list[int] = []
        self._offset_counts: dict[int, int] = {}
        for info in zf.infolist():
            norm = _normalize_zip_path(info.filename)
            self._by_exact[norm] = info
            self._by_lower[norm.lower()] = info
            off = info.header_offset
            offsets.append(off)
            self._offset_counts[off] = self._offset_counts.get(off, 0) + 1
        raw_start_dir = getattr(zf, "start_dir", None)
        if isinstance(raw_start_dir, int) and 0 <= raw_start_dir <= self.archive_size:
            self._data_end = raw_start_dir
        else:
            self._data_end = self.archive_size
        sorted_unique = sorted(set(offsets))
        self._end_offsets: dict[int, int] = {}
        for idx, off in enumerate(sorted_unique):
            nxt = (
                sorted_unique[idx + 1]
                if idx + 1 < len(sorted_unique)
                else self._data_end
            )
            self._end_offsets[off] = min(nxt, self._data_end)

    def __enter__(self) -> OoxmlPackage:
        return self

    def __exit__(self, *_exc: object) -> None:
        self.close()

    def close(self) -> None:
        self.zf.close()

    def get_info(self, member_name: str) -> zipfile.ZipInfo | None:
        norm = _normalize_zip_path(member_name)
        info = self._by_exact.get(norm)
        if info is not None:
            return info
        return self._by_lower.get(norm.lower())

    def has_member(self, member_name: str) -> bool:
        return self.get_info(member_name) is not None

    def _account_nonstream_bytes(self, n: int) -> None:
        self._total_nonstream_bytes += n
        if self._total_nonstream_bytes > MAX_TOTAL_XML_BYTES:
            raise UnsafeArchiveError(
                "Archive total XML size exceeds safe decompression limit."
            )

    def open_xml_stream(
        self,
        member_name: str,
        *,
        max_bytes: int = MAX_XML_PART_BYTES,
        max_ratio: float | None = None,
        max_token_bytes: int = MAX_XML_TOKEN_BYTES,
    ) -> BoundedXmlStream:
        info = self.get_info(member_name)
        if info is None:
            raise InvalidArchiveError(f"Missing XML part: {member_name}")
        if info.flag_bits & 0x1:
            raise EncryptedFileError("Encrypted ZIP entry")
        raw: IO[bytes]
        try:
            raw = self.zf.open(info, "r")
        except RuntimeError as e:
            if "encrypted" in str(e).lower() or "password" in str(e).lower():
                raise EncryptedFileError(str(e)) from e
            raise InvalidArchiveError(str(e)) from e
        except zipfile.BadZipFile as e:
            msg = str(e)
            if (
                self._path is not None
                and "File name in directory" in msg
                and "and header" in msg
                and self._offset_counts.get(info.header_offset, 0) == 1
            ):
                end_off = self._end_offsets.get(
                    info.header_offset, self._data_end
                )
                raw = _MismatchedZipMemberStream(  # type: ignore[assignment]
                    self._path, info, end_offset=end_off
                )
            else:
                raise InvalidArchiveError(msg) from e
        except (OSError, NotImplementedError, zlib.error) as e:
            raise InvalidArchiveError(str(e)) from e
        effective_comp = min(max(info.compress_size, 1), self._archive_size)
        lower = _normalize_zip_path(info.filename).lower()
        if max_ratio is None:
            max_ratio = _max_ratio_for_member(lower)
        on_bytes = (
            None
            if _is_streamable_xml(lower)
            else self._account_nonstream_bytes
        )
        return BoundedXmlStream(
            raw,
            compress_size=effective_comp,
            max_bytes=max_bytes,
            max_ratio=max_ratio,
            max_token_bytes=max_token_bytes,
            on_bytes=on_bytes,
        )

    def parse_xml(
        self,
        member_name: str,
        *,
        max_bytes: int = MAX_XML_PART_BYTES,
        max_elements: int | None = None,
    ) -> ET.Element:
        """Parse a bounded XML part into an ElementTree root with depth/DTD guards."""
        elem_limit = (
            MAX_PARSE_XML_ELEMENTS if max_elements is None else max_elements
        )
        root: ET.Element | None = None
        elem_count = 0
        for event, elem, depth in self.iterparse_xml(
            member_name,
            max_bytes=max_bytes,
            max_ratio=MAX_COMPRESSION_RATIO,
        ):
            if event == "start":
                elem_count += 1
                self._total_parse_xml_elements += 1
                if (
                    elem_count > elem_limit
                    or self._total_parse_xml_elements
                    > MAX_TOTAL_PARSE_XML_ELEMENTS
                ):
                    raise UnsafeArchiveError(
                        "XML part exceeds safe element count limit."
                    )
                if depth == 1 and root is None:
                    root = elem
        if root is None:
            raise InvalidArchiveError(f"Empty XML part: {member_name}")
        return root

    def iterparse_xml(
        self,
        member_name: str,
        *,
        max_bytes: int = MAX_STREAM_PART_BYTES,
        max_ratio: float | None = None,
    ) -> Iterator[tuple[str, ET.Element, int]]:
        """Stream-parse an XML part yielding (event, elem, depth) safely."""
        depth = 0
        with self.open_xml_stream(
            member_name, max_bytes=max_bytes, max_ratio=max_ratio
        ) as stream:
            try:
                for event, elem in ET.iterparse(stream, events=("start", "end")):
                    if event == "start":
                        depth += 1
                        if depth > MAX_XML_DEPTH:
                            raise UnsafeArchiveError(
                                "XML nesting depth exceeds safe limit."
                            )
                        yield event, elem, depth
                    else:
                        yield event, elem, depth
                        depth -= 1
            except ET.ParseError as e:
                raise InvalidArchiveError(f"Malformed XML: {e}") from e
            except (zipfile.BadZipFile, OSError, EOFError, zlib.error) as e:
                raise InvalidArchiveError(f"Corrupt archive stream: {e}") from e

    def read_rels(self, part_path: str = "") -> dict[str, tuple[str, str]]:
        """Read OPC relationships for a part (empty string for package root).

        Returns {rId: (rel_type, resolved_member_path)}. External and traversal
        targets are ignored.
        """
        norm = _normalize_zip_path(part_path)
        if not norm:
            rels_path = "_rels/.rels"
            base_dir = ""
        else:
            base_dir, filename = posixpath.split(norm)
            rels_path = (
                f"{base_dir}/_rels/{filename}.rels"
                if base_dir
                else f"_rels/{filename}.rels"
            )

        if not self.has_member(rels_path):
            return {}

        root = self.parse_xml(rels_path, max_bytes=16 * 1024 * 1024)
        result: dict[str, tuple[str, str]] = {}
        for child in root:
            if local_tag(child.tag) != "Relationship":
                continue
            if (child.get("TargetMode") or "").lower() == "external":
                continue
            rid = child.get("Id")
            rel_type = child.get("Type") or ""
            target = child.get("Target") or ""
            if not rid or not target:
                continue
            resolved = _resolve_opc_target(base_dir, target)
            if resolved is not None:
                result[rid] = (rel_type, resolved)
        return result


def _resolve_opc_target(base_dir: str, target: str) -> str | None:
    """Resolve an OPC relationship target safely within the archive root."""
    cleaned = target.replace("\\", "/")
    if cleaned.startswith("/"):
        joined = cleaned.lstrip("/")
    elif base_dir:
        joined = f"{base_dir}/{cleaned}"
    else:
        joined = cleaned
    norm = posixpath.normpath(joined)
    if norm in ("", ".") or norm.startswith("../") or norm == "..":
        return None
    return norm


def _decode_prolog_prefix(buf: bytes) -> str:
    """Decode XML prolog bytes supporting UTF-8, UTF-16, and UTF-32."""
    if buf.startswith(b"\xff\xfe\x00\x00"):
        usable = len(buf) - (len(buf) % 4)
        return buf[4:usable].decode("utf-32-le", errors="ignore")
    if buf.startswith(b"\x00\x00\xfe\xff"):
        usable = len(buf) - (len(buf) % 4)
        return buf[4:usable].decode("utf-32-be", errors="ignore")
    if buf.startswith((b"\xff\xfe", b"\xfe\xff")):
        usable = len(buf) - (len(buf) % 2)
        return buf[:usable].decode("utf-16", errors="ignore")
    if len(buf) >= 2 and buf[0] == 0 and buf[1] in (0x3C, 0x20, 0x09, 0x0A, 0x0D):
        usable = len(buf) - (len(buf) % 2)
        return buf[:usable].decode("utf-16-be", errors="ignore")
    if len(buf) >= 2 and buf[1] == 0 and buf[0] in (0x3C, 0x20, 0x09, 0x0A, 0x0D):
        usable = len(buf) - (len(buf) % 2)
        return buf[:usable].decode("utf-16-le", errors="ignore")
    if buf.startswith(b"\xef\xbb\xbf"):
        return buf[3:].decode("utf-8", errors="ignore")
    return buf.decode("utf-8", errors="ignore")


def _scan_xml_prolog(buf: bytes) -> str:
    """Scan XML prolog before the root element; reject any DTD declaration.

    Returns 'done' once the root element opens, or 'need_more' if incomplete.
    Raises UnsafeArchiveError if a <!DOCTYPE / <!ENTITY declaration appears.
    """
    if len(buf) < 4:
        return "need_more"

    text = _decode_prolog_prefix(buf)
    n = len(text)
    i = 0

    while i < n:
        while i < n and text[i] in " \t\r\n\ufeff":
            i += 1
        if i >= n:
            return "need_more"
        if text[i] != "<":
            # Invalid prolog; let XML parser report ParseError.
            return "done"
        if i + 1 >= n:
            return "need_more"

        nxt = text[i + 1]
        if nxt == "?":
            end = text.find("?>", i + 2)
            if end == -1:
                return "need_more"
            i = end + 2
            continue

        if nxt == "!":
            if n - i < 4:
                return "need_more"
            if text.startswith("<!--", i):
                end = text.find("-->", i + 4)
                if end == -1:
                    return "need_more"
                i = end + 3
                continue
            raise UnsafeArchiveError(
                "XML DTD/entity declarations are not allowed."
            )

        # Opening of root element tag (<root ...>).
        return "done"

    return "need_more"


def _detect_lt_needle(buf: bytes) -> bytes:
    """Return the byte representation of '<' for the XML stream's encoding."""
    if buf.startswith(b"\xff\xfe\x00\x00"):
        return b"<\x00\x00\x00"
    if buf.startswith(b"\x00\x00\xfe\xff"):
        return b"\x00\x00\x00<"
    if buf.startswith(b"\xff\xfe"):
        return b"<\x00"
    if buf.startswith(b"\xfe\xff"):
        return b"\x00<"
    if len(buf) >= 2 and buf[0] == 0 and buf[1] in (0x3C, 0x20, 0x09, 0x0A, 0x0D):
        return b"\x00<"
    if len(buf) >= 2 and buf[1] == 0 and buf[0] in (0x3C, 0x20, 0x09, 0x0A, 0x0D):
        return b"<\x00"
    return b"<"


class BoundedXmlStream:
    """File-like wrapper bounding decompressed bytes, ratio, token span, and DTDs."""

    def __init__(
        self,
        raw: IO[bytes],
        *,
        compress_size: int,
        max_bytes: int,
        max_ratio: float = MAX_COMPRESSION_RATIO,
        max_token_bytes: int = MAX_XML_TOKEN_BYTES,
        on_bytes: Callable[[int], None] | None = None,
    ) -> None:
        self._raw = raw
        self._compress_size = max(compress_size, 1)
        self._max_bytes = max_bytes
        self._max_ratio = max_ratio
        self._max_token_bytes = max_token_bytes
        self._on_bytes = on_bytes
        self._total_read = 0
        self._prolog_done = False
        self._prolog_buf = bytearray()
        self._lt_needle: bytes | None = None
        self._lt_tail = b""
        self._bytes_since_lt = 0

    def __enter__(self) -> BoundedXmlStream:
        return self

    def __exit__(self, *_exc: object) -> None:
        self.close()

    def close(self) -> None:
        self._raw.close()

    def _check_token_span(self, chunk: bytes) -> None:
        limit = self._max_token_bytes
        if limit <= 0:
            return
        needle = self._lt_needle or b"<"
        nlen = len(needle)
        if nlen == 1:
            clen = len(chunk)
            if clen <= limit:
                last_lt = chunk.rfind(needle)
                if last_lt == -1:
                    self._bytes_since_lt += clen
                    if self._bytes_since_lt > limit:
                        raise UnsafeArchiveError(
                            "XML text or tag exceeds safe size limit."
                        )
                else:
                    if self._bytes_since_lt + last_lt > limit:
                        first_lt = chunk.find(needle)
                        if self._bytes_since_lt + first_lt > limit:
                            raise UnsafeArchiveError(
                                "XML text or tag exceeds safe size limit."
                            )
                    self._bytes_since_lt = clen - last_lt - 1
            else:
                pos = 0
                while True:
                    idx = chunk.find(needle, pos)
                    if idx == -1:
                        self._bytes_since_lt += clen - pos
                        if self._bytes_since_lt > limit:
                            raise UnsafeArchiveError(
                                "XML text or tag exceeds safe size limit."
                            )
                        break
                    if self._bytes_since_lt + (idx - pos) > limit:
                        raise UnsafeArchiveError(
                            "XML text or tag exceeds safe size limit."
                        )
                    self._bytes_since_lt = 0
                    pos = idx + 1
            return

        combined = self._lt_tail + chunk
        tail_len = len(self._lt_tail)
        pos = 0
        found_any = False
        while True:
            idx = combined.find(needle, pos)
            if idx == -1:
                break
            if not found_any:
                span = self._bytes_since_lt + max(0, idx - tail_len)
                found_any = True
            else:
                span = idx - pos
            if span > limit:
                raise UnsafeArchiveError(
                    "XML text or tag exceeds safe size limit."
                )
            self._bytes_since_lt = 0
            pos = idx + nlen
        if not found_any:
            self._bytes_since_lt += len(chunk)
        else:
            self._bytes_since_lt = len(combined) - pos
        if self._bytes_since_lt > limit:
            raise UnsafeArchiveError(
                "XML text or tag exceeds safe size limit."
            )
        keep = nlen - 1
        self._lt_tail = combined[-keep:] if len(combined) >= keep else combined

    def read(self, size: int = -1) -> bytes:
        try:
            chunk = self._raw.read(size)
        except (
            zipfile.BadZipFile,
            OSError,
            EOFError,
            zlib.error,
            NotImplementedError,
        ) as e:
            raise InvalidArchiveError(f"Corrupt archive stream: {e}") from e

        if not chunk:
            if not self._prolog_done and self._prolog_buf:
                _scan_xml_prolog(bytes(self._prolog_buf))
                self._prolog_done = True
                self._prolog_buf.clear()
            return b""

        self._total_read += len(chunk)
        if self._on_bytes is not None:
            self._on_bytes(len(chunk))
        if self._total_read > self._max_bytes:
            raise UnsafeArchiveError(
                "XML content exceeds safe decompression size limit."
            )
        if (
            self._total_read > RATIO_THRESHOLD_BYTES
            and (self._total_read / self._compress_size) > self._max_ratio
        ):
            raise UnsafeArchiveError(
                "Archive exceeds safe decompression ratio (possible zip bomb)."
            )

        if not self._prolog_done:
            self._prolog_buf.extend(chunk)
            if self._lt_needle is None and len(self._prolog_buf) >= 4:
                self._lt_needle = _detect_lt_needle(bytes(self._prolog_buf[:4]))
            state = _scan_xml_prolog(bytes(self._prolog_buf))
            if state == "done":
                self._prolog_done = True
                self._prolog_buf.clear()
            elif len(self._prolog_buf) > MAX_PROLOG_BYTES:
                raise UnsafeArchiveError("XML prolog exceeds safe size limit.")

        self._check_token_span(chunk)

        return chunk


def _detect_ooxml_type(lower_names: set[str]) -> str | None:
    """Infer the actual OOXML format from ZIP entry names."""
    has_word = "word/document.xml" in lower_names or any(
        n.startswith("word/") and n.endswith(".xml") for n in lower_names
    )
    has_xl = "xl/workbook.xml" in lower_names or any(
        n.startswith("xl/") and n.endswith(".xml") for n in lower_names
    )
    has_ppt = "ppt/presentation.xml" in lower_names or any(
        n.startswith("ppt/") and n.endswith(".xml") for n in lower_names
    )
    matches = [
        ext
        for present, ext in (
            (has_word, ".docx"),
            (has_xl, ".xlsx"),
            (has_ppt, ".pptx"),
        )
        if present
    ]
    if len(matches) == 1:
        return matches[0]
    return None


def open_ooxml(path: Path, expected_ext: str) -> OoxmlPackage:
    """Validate and open an OOXML archive safely.

    Raises EncryptedFileError, WrongFormatError, UnsafeArchiveError,
    InvalidArchiveError, or OSError (if file cannot be opened).
    """
    check_ole2_header(path)

    try:
        archive_size = max(path.stat().st_size, 1)
    except OSError:
        archive_size = 1

    try:
        zf = zipfile.ZipFile(path, "r")
    except (zipfile.BadZipFile, zipfile.LargeZipFile) as e:
        raise InvalidArchiveError(str(e)) from e

    try:
        infos = zf.infolist()
        if len(infos) > MAX_ZIP_ENTRIES:
            raise UnsafeArchiveError(
                f"Archive contains too many entries ({len(infos):,})."
            )

        lower_names: set[str] = set()
        total_nonstream_xml_uncomp = 0
        total_dom_xml_uncomp = 0
        total_dom_xml_comp = 0
        total_all_xml_uncomp = 0
        total_all_xml_comp = 0

        for info in infos:
            norm = _normalize_zip_path(info.filename)
            lower = norm.lower()
            lower_names.add(lower)

            if not _is_xml_member(lower):
                continue

            if info.flag_bits & 0x1:
                raise EncryptedFileError("ZIP entry is encrypted")

            streamable = _is_streamable_xml(lower)
            max_part = (
                MAX_STREAM_PART_BYTES if streamable else MAX_XML_PART_BYTES
            )
            max_ratio = _max_ratio_for_member(lower)
            if info.file_size > max_part:
                raise UnsafeArchiveError(
                    "Archive XML part exceeds safe decompression size limit."
                )
            eff_comp = min(max(info.compress_size, 1), archive_size)
            if (
                info.file_size > RATIO_THRESHOLD_BYTES
                and (info.file_size / eff_comp) > max_ratio
            ):
                raise UnsafeArchiveError(
                    "Archive exceeds safe decompression ratio (possible zip bomb)."
                )
            if not streamable:
                total_nonstream_xml_uncomp += info.file_size
                if lower != "word/document.xml":
                    total_dom_xml_uncomp += info.file_size
                    total_dom_xml_comp += eff_comp
            total_all_xml_uncomp += info.file_size
            total_all_xml_comp += eff_comp

        if total_nonstream_xml_uncomp > MAX_TOTAL_XML_BYTES:
            raise UnsafeArchiveError(
                "Archive total XML size exceeds safe decompression limit."
            )
        eff_dom_comp = min(max(total_dom_xml_comp, 1), archive_size)
        if (
            total_dom_xml_uncomp > RATIO_THRESHOLD_BYTES
            and (total_dom_xml_uncomp / eff_dom_comp) > MAX_COMPRESSION_RATIO
        ):
            raise UnsafeArchiveError(
                "Archive exceeds safe decompression ratio (possible zip bomb)."
            )
        eff_total_comp = min(max(total_all_xml_comp, 1), archive_size)
        if (
            total_all_xml_uncomp > RATIO_THRESHOLD_BYTES
            and (total_all_xml_uncomp / eff_total_comp)
            > MAX_STREAM_COMPRESSION_RATIO
        ):
            raise UnsafeArchiveError(
                "Archive exceeds safe decompression ratio (possible zip bomb)."
            )

        detected = _detect_ooxml_type(lower_names)
        if detected is not None and detected != expected_ext.lower():
            raise WrongFormatError(detected)
    except Exception:
        zf.close()
        raise

    return OoxmlPackage(zf, archive_size, path)
