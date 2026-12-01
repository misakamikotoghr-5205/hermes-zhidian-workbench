"""Read-only path containment and archive safety guards for zhidian-workbench."""

from __future__ import annotations

import os
import re
import zipfile
from pathlib import Path
from typing import Callable, Optional

MAX_READ_BYTES = 16 * 1024 * 1024
MAX_XML_UNCOMPRESSED_BYTES = 32 * 1024 * 1024
MAX_ZIP_ENTRIES = 2048

_FALLBACK_DENIED_BASENAMES: frozenset[str] = frozenset({
    ".env", ".env.local", ".env.development", ".env.production", ".env.test",
    ".env.staging", ".envrc", "auth.json", "auth.json.corrupt", "auth.lock",
    ".anthropic_oauth.json", "google_token.json", "google_client_secret.json",
    "google_oauth_pending.json", "google_oauth.json", "webhook_subscriptions.json",
    "vault.key", "vault.json.enc", "mcp.json", ".netrc", "_netrc", ".pgpass",
    ".npmrc", ".pypirc", ".git-credentials", "id_rsa", "id_ed25519", "id_ecdsa", "id_dsa",
})
_FALLBACK_DENIED_DIRS: frozenset[str] = frozenset(
    {".ssh", ".aws", ".gnupg", ".kube", ".docker", ".azure", ".hermes", ".zhidian"}
)
_FALLBACK_DENIED_POSIX_ROOTS: frozenset[str] = frozenset({"dev", "proc", "etc"})
_DISALLOWED_XML_MARKERS = re.compile(rb"<!(?:DOCTYPE|ENTITY)\b", re.IGNORECASE)


class PathSafetyError(ValueError):
    """Raised when a path or archive violates containment or safety policy."""


def _load_hermes_file_safety() -> tuple[
    Optional[Callable[[str], Optional[str]]],
    Optional[Callable[..., Optional[str]]],
]:
    try:
        from agent.file_safety import get_read_block_error, get_write_denied_error

        return get_read_block_error, get_write_denied_error
    except ImportError:
        return None, None


def is_nt_or_unc_path(raw_path: str) -> bool:
    norm = str(raw_path).replace("/", "\\")
    return norm.startswith(("\\??\\", "\\\\.\\", "\\\\?\\", "\\\\"))


def check_raw_path_safety(raw_path: str) -> str:
    if not isinstance(raw_path, str):
        raise PathSafetyError("Path must be a string.")
    cleaned = raw_path.strip()
    if not cleaned:
        raise PathSafetyError("Path must not be empty.")
    if "\x00" in cleaned or any(ord(ch) < 32 for ch in cleaned):
        raise PathSafetyError("Path must not contain NUL or control characters.")
    if is_nt_or_unc_path(cleaned):
        raise PathSafetyError(f"Access denied: '{cleaned}' uses a Windows NT/device namespace or UNC share.")
    if any(seg == ".." for seg in cleaned.replace("\\", "/").split("/") if seg):
        raise PathSafetyError(f"Access denied: '{cleaned}' contains parent-directory traversal ('..').")
    return cleaned


def _fallback_denylist_error(candidate: str) -> Optional[str]:
    text = str(candidate)
    if is_nt_or_unc_path(text):
        return f"Access denied: '{text}' uses a disallowed Windows namespace or UNC path."
    p = Path(text)
    if len(p.parts) >= 2 and p.parts[0] == "/" and p.parts[1].casefold() in _FALLBACK_DENIED_POSIX_ROOTS:
        return f"Access denied: '{text}' targets a protected system directory."
    for seg in (part.casefold() for part in p.parts):
        if seg in _FALLBACK_DENIED_DIRS:
            return f"Access denied: '{text}' lies inside protected directory '{seg}'."
    if p.name and p.name.casefold() in _FALLBACK_DENIED_BASENAMES:
        return f"Access denied: '{text}' is a protected credential or environment file."
    return None


def _check_hermes_or_fallback_guards(raw_candidate: str, resolved_path: str) -> None:
    read_fn, write_fn = _load_hermes_file_safety()
    if read_fn is not None or write_fn is not None:
        for cand in (raw_candidate, resolved_path):
            if read_fn is not None:
                if err := read_fn(cand):
                    raise PathSafetyError(err)
            if write_fn is not None:
                err = write_fn(cand, verb="Access")
                if err and "HERMES_WRITE_SAFE_ROOT" not in err:
                    raise PathSafetyError(err)
        return
    for cand in (raw_candidate, resolved_path):
        if err := _fallback_denylist_error(cand):
            raise PathSafetyError(err)


def _is_realpath_contained(root_real: str, target_real: str) -> bool:
    try:
        common = os.path.commonpath([root_real, target_real])
    except ValueError:
        return False
    return os.path.normcase(common) == os.path.normcase(root_real)


def resolve_workspace_root(configured_root: Optional[str] = None) -> Path:
    if configured_root is not None and str(configured_root).strip():
        expanded = os.path.expanduser(check_raw_path_safety(str(configured_root)))
        if is_nt_or_unc_path(expanded):
            raise PathSafetyError(f"Access denied: workspace_root '{configured_root}' resolves to a disallowed namespace.")
        root_real = os.path.realpath(expanded)
    else:
        root_real = os.path.realpath(os.getcwd())
    root_path = Path(root_real)
    if not root_path.exists() or not root_path.is_dir():
        raise PathSafetyError(f"Workspace root directory does not exist: '{root_real}'.")
    return root_path


def validate_read_path(
    target_path: str,
    workspace_root: Optional[str] = None,
    *,
    require_file: bool = True,
    require_dir: bool = False,
    max_bytes: int = MAX_READ_BYTES,
) -> Path:
    root_real = str(resolve_workspace_root(workspace_root))
    cleaned = check_raw_path_safety(target_path)
    expanded = os.path.expanduser(cleaned)
    if is_nt_or_unc_path(expanded):
        raise PathSafetyError(f"Access denied: '{cleaned}' expands to a disallowed namespace or UNC path.")
    raw_cand = expanded if os.path.isabs(expanded) else os.path.join(root_real, expanded)
    resolved_str = os.path.realpath(raw_cand)
    if not _is_realpath_contained(root_real, resolved_str):
        raise PathSafetyError(f"Access denied: '{cleaned}' resolves outside workspace_root '{root_real}'.")
    _check_hermes_or_fallback_guards(raw_cand, resolved_str)

    resolved = Path(resolved_str)
    if not resolved.exists():
        raise PathSafetyError(f"Path not found: '{cleaned}'.")
    if require_dir and not resolved.is_dir():
        raise PathSafetyError(f"Expected a directory: '{cleaned}'.")
    if require_file and not resolved.is_file():
        raise PathSafetyError(f"Expected a regular file: '{cleaned}'.")
    if require_file:
        try:
            size = resolved.stat().st_size
        except OSError as exc:
            raise PathSafetyError(f"Unable to inspect file '{cleaned}': {exc}") from exc
        if size > max_bytes:
            raise PathSafetyError(f"File '{cleaned}' exceeds the {max_bytes // (1024 * 1024)} MiB read limit ({size} bytes).")
    return resolved


def is_safe_contained_entry(entry_path: Path, root_real: str) -> bool:
    try:
        raw_str = str(entry_path)
        if is_nt_or_unc_path(raw_str):
            return False
        resolved_str = os.path.realpath(raw_str)
        if not _is_realpath_contained(root_real, resolved_str):
            return False
        _check_hermes_or_fallback_guards(raw_str, resolved_str)
        return True
    except (PathSafetyError, OSError):
        return False


def safe_read_zip_member(
    zf: zipfile.ZipFile,
    member_name: str,
    *,
    max_bytes: int = MAX_XML_UNCOMPRESSED_BYTES,
    disallow_xml_dtd: bool = True,
) -> bytes:
    infos = zf.infolist()
    if len(infos) > MAX_ZIP_ENTRIES:
        raise PathSafetyError(f"Archive exceeds maximum entry count ({len(infos)} > {MAX_ZIP_ENTRIES}).")
    try:
        info = zf.getinfo(member_name)
    except KeyError as exc:
        raise PathSafetyError(f"Archive missing required member '{member_name}'.") from exc
    if info.file_size > max_bytes:
        raise PathSafetyError(f"Archive member '{member_name}' exceeds decompression cap ({info.file_size} > {max_bytes} bytes).")
    with zf.open(info, "r") as handle:
        data = handle.read(max_bytes + 1)
    if len(data) > max_bytes:
        raise PathSafetyError(f"Archive member '{member_name}' expanded past decompression cap ({max_bytes} bytes).")
    if disallow_xml_dtd and _DISALLOWED_XML_MARKERS.search(data):
        raise PathSafetyError(f"Archive member '{member_name}' contains disallowed XML DOCTYPE/ENTITY declarations.")
    return data
