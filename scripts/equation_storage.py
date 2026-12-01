"""Read embedded MathType native equation data without starting an Office host."""

import hashlib
import struct


def compound_stream(data: bytes, name: str) -> bytes | None:
    """Read CFB regular/mini streams with bounded chain traversal; no OLE activation."""
    if len(data) < 512 or data[:8] != bytes.fromhex("d0cf11e0a1b11ae1"):
        return None
    size = 1 << struct.unpack_from("<H", data, 30)[0]
    mini = 1 << struct.unpack_from("<H", data, 32)[0]
    if size not in (512, 4096) or mini != 64:
        raise ValueError("Unsupported compound storage sector size")
    def sector(index):
        start = (index + 1) * size
        if index >= 0xFFFFFFFA or start + size > len(data):
            raise ValueError("Invalid compound storage sector")
        return data[start:start + size]
    difat = list(struct.unpack_from("<109I", data, 76))
    next_difat, count = struct.unpack_from("<II", data, 68)
    seen = set()
    for _ in range(count):
        if next_difat in seen or len(seen) > len(data) // size:
            raise ValueError("Cyclic DIFAT")
        seen.add(next_difat)
        values = struct.unpack("<" + "I" * (size // 4), sector(next_difat))
        difat.extend(values[:-1]); next_difat = values[-1]
    fat = []
    for index in difat:
        if index < 0xFFFFFFFA:
            fat.extend(struct.unpack("<" + "I" * (size // 4), sector(index)))
    def chain(first, table, get_sector):
        result, seen = [], set()
        while first < 0xFFFFFFFA:
            if first in seen or first >= len(table):
                raise ValueError("Invalid or cyclic compound storage chain")
            seen.add(first); result.append(get_sector(first)); first = table[first]
        return b"".join(result)
    directory = chain(struct.unpack_from("<I", data, 48)[0], fat, sector)
    root = None; wanted = None
    for offset in range(0, len(directory) - 127, 128):
        entry = directory[offset:offset + 128]
        length = struct.unpack_from("<H", entry, 64)[0]
        label = entry[:max(0, length - 2)].decode("utf-16-le", errors="replace")
        if entry[66] == 5: root = entry
        if entry[66] == 2 and label == name: wanted = entry
    if wanted is None: return None
    length = struct.unpack_from("<Q", wanted, 120)[0]
    if length > len(data): raise ValueError("Compound stream length exceeds storage")
    first = struct.unpack_from("<I", wanted, 116)[0]
    if length >= struct.unpack_from("<I", data, 56)[0]:
        return chain(first, fat, sector)[:length]
    if root is None: raise ValueError("Missing compound root")
    mini_fat_bytes = chain(struct.unpack_from("<I", data, 60)[0], fat, sector)
    mini_fat = struct.unpack("<" + "I" * (len(mini_fat_bytes) // 4), mini_fat_bytes)
    mini_data = chain(struct.unpack_from("<I", root, 116)[0], fat, sector)
    def mini_sector(index):
        if (index + 1) * mini > len(mini_data): raise ValueError("Invalid mini sector")
        return mini_data[index * mini:(index + 1) * mini]
    return chain(first, mini_fat, mini_sector)[:length]


def native_equation(data: bytes) -> tuple[bytes, bytes]:
    native = compound_stream(data, "Equation Native")
    if native is None: raise ValueError("No Equation Native stream")
    if len(native) < 34: raise ValueError("Truncated Equation Native")
    header, count = struct.unpack_from("<H", native)[0], struct.unpack_from("<I", native, 8)[0]
    if header != 28 or count < 6 or count > len(native) - header or native[header] != 5:
        raise ValueError("Unsupported or malformed MathType MTEF 5 data")
    return native[header:header + count], native


def native_info(data: bytes) -> dict:
    mtef, native = native_equation(data)
    return {"native_sha256": hashlib.sha256(mtef).hexdigest(),
            "native_stream_sha256": hashlib.sha256(native).hexdigest(), "mtef_bytes": len(mtef)}
