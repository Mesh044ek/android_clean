"""
Helpers for working with Android SAF (Storage Access Framework) URIs.
"""

from __future__ import annotations

from typing import Optional

from kivy.logger import Logger

try:  # pragma: no cover - only on Android
    from jnius import autoclass  # type: ignore
except Exception:  # noqa: BLE001
    autoclass = None  # type: ignore[misc]


def _ensure_android():
    if autoclass is None:
        raise RuntimeError("SAF helpers require Android environment with pyjnius")


def normalize_raw_uri(uri_str: str) -> str:
    """
    Convert ``raw:/storage/...`` identifiers into valid ``file://`` URIs.
    """
    if not uri_str:
        return uri_str
    if uri_str.startswith("raw:"):
        raw_path = uri_str[4:]
        if raw_path.startswith("file://"):
            return raw_path
        if raw_path.startswith("/"):
            return f"file://{raw_path}"
    return uri_str


def copy_from_uri_to_file(uri_str: str, dst_path: str) -> None:
    """
    Copy content referenced by a SAF URI into ``dst_path``.
    """
    if not uri_str:
        raise ValueError("empty uri")

    _ensure_android()

    uri_str = normalize_raw_uri(uri_str)
    PythonActivity = autoclass("org.kivy.android.PythonActivity")
    Uri = autoclass("android.net.Uri")
    Array = autoclass("java.lang.reflect.Array")
    ByteCls = autoclass("java.lang.Byte")

    activity = PythonActivity.mActivity
    cr = activity.getContentResolver()
    uri = Uri.parse(uri_str)

    Logger.info(f"[PRICE] COPY: opening stream {uri_str} -> {dst_path}")
    ins = cr.openInputStream(uri)
    if ins is None:
        raise RuntimeError("openInputStream returned None")

    total = 0
    buf_size = 256 * 1024
    buf = Array.newInstance(ByteCls.TYPE, buf_size)  # Java byte[] without jarray
    try:
        with open(dst_path, "wb") as out:
            while True:
                read_bytes = ins.read(buf)
                if read_bytes is None or read_bytes <= 0:
                    break
                out.write(bytes(buf[:read_bytes]))
                total += int(read_bytes)
    finally:
        try:
            ins.close()
        except Exception:  # noqa: BLE001
            Logger.exception("[PRICE] COPY: failed to close input stream")

    if total <= 0:
        raise RuntimeError("SAF copy produced empty file")
    Logger.info(f"[PRICE] COPY done: {total} bytes -> {dst_path}")


def copy_file_to_uri(src_path: str, uri_str: str) -> None:
    """
    Copy local file into a SAF URI destination (e.g., user-selected document).
    """
    if not uri_str:
        raise ValueError("empty uri")
    if not src_path:
        raise ValueError("empty src")

    _ensure_android()

    uri_str = normalize_raw_uri(uri_str)
    PythonActivity = autoclass("org.kivy.android.PythonActivity")
    Uri = autoclass("android.net.Uri")

    activity = PythonActivity.mActivity
    cr = activity.getContentResolver()
    uri = Uri.parse(uri_str)

    Logger.info(f"[ZONES] SAF export start: {src_path} -> {uri_str}")
    outs = cr.openOutputStream(uri)
    if outs is None:
        raise RuntimeError("openOutputStream returned None")

    total = 0
    try:
        with open(src_path, "rb") as src:
            buf = bytearray(64 * 1024)
            while True:
                read_bytes = src.readinto(buf)
                if not read_bytes:
                    break
                outs.write(buf[:read_bytes])
                total += read_bytes
        outs.flush()
    finally:
        try:
            outs.close()
        except Exception:  # noqa: BLE001
            pass
    Logger.info(f"[ZONES] SAF export done: {total} bytes -> {uri_str}")


def get_display_name_from_uri(uri_str: str) -> Optional[str]:
    """
    Query the SAF provider for ``OpenableColumns.DISPLAY_NAME``.
    """
    if not uri_str:
        return None

    try:
        _ensure_android()
        PythonActivity = autoclass("org.kivy.android.PythonActivity")
        Uri = autoclass("android.net.Uri")
        OpenableColumns = autoclass("android.provider.OpenableColumns")

        activity = PythonActivity.mActivity
        cr = activity.getContentResolver()
        uri = Uri.parse(uri_str)
        cursor = cr.query(uri, [OpenableColumns.DISPLAY_NAME], None, None, None)
        if cursor is None:
            return None
        try:
            if cursor.moveToFirst():
                idx = cursor.getColumnIndex(OpenableColumns.DISPLAY_NAME)
                if idx >= 0:
                    return cursor.getString(idx)
        finally:
            cursor.close()
    except Exception:  # noqa: BLE001
        Logger.exception("[PRICE] Failed to query SAF display name")
        return None
    return None
