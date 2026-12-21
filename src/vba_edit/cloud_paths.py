"""Local identity and offline availability for Windows cloud sync folders."""

import ctypes
import logging
import winreg
from pathlib import Path
from urllib.parse import unquote, urlsplit

from vba_edit.source_io import is_reserved_path

logger = logging.getLogger(__name__)


def onedrive_roots() -> list[tuple[str, Path]]:
    """Read the current user's registered URL namespaces and local mounts."""
    roots = []
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\SyncEngines\Providers\OneDrive") as providers:
            for index in range(winreg.QueryInfoKey(providers)[0]):
                try:
                    with winreg.OpenKey(providers, winreg.EnumKey(providers, index)) as provider:
                        namespace = winreg.QueryValueEx(provider, "UrlNamespace")[0]
                        mount = Path(winreg.QueryValueEx(provider, "MountPoint")[0])
                        if (
                            isinstance(namespace, str)
                            and namespace
                            and mount.is_absolute()
                            and not mount.drive.startswith("\\\\")
                        ):
                            roots.append((namespace, mount))
                except (OSError, TypeError, ValueError):
                    continue
    except OSError:
        pass
    return roots


def _url_parts(url: str) -> tuple[str, ...]:
    parsed = urlsplit(url)
    if parsed.scheme != "https" or not parsed.netloc or parsed.username is not None:
        raise ValueError("Unsupported cloud URL")
    path = parsed.path.strip("/")
    if not path:
        return (parsed.netloc,)
    parts = tuple(unquote(part, errors="strict") for part in path.split("/"))
    for part in parts:
        if part in {"", ".", ".."} or ":" in part or "/" in part or "\\" in part or is_reserved_path(part):
            raise ValueError("Invalid cloud path component")
    return (parsed.netloc, *parts)


def local_cloud_file(url: str) -> Path | None:
    """Resolve only unambiguous OneDrive URLs, using the most specific registered mount."""
    try:
        parts = _url_parts(url)
    except ValueError:
        return None
    folded = tuple(part.casefold() for part in parts)
    matches = []
    for namespace, mount in onedrive_roots():
        try:
            prefix = tuple(part.casefold() for part in _url_parts(namespace))
        except ValueError:
            continue
        if len(prefix) < len(parts) and folded[: len(prefix)] == prefix:
            matches.append((len(prefix), mount))
    if not matches:
        return None
    longest = max(length for length, _ in matches)
    mounts = {mount for length, mount in matches if length == longest}
    if len(mounts) != 1:
        return None
    try:
        root = mounts.pop().resolve(strict=True)
        local = root.joinpath(*parts[longest:]).resolve(strict=True)
        if local.is_relative_to(root) and local.is_file():
            return local
    except (OSError, ValueError, RuntimeError):
        pass
    return None


def is_cloud_folder(folder: Path) -> bool:
    """Query Windows Cloud Files for the nearest existing parent, including non-OneDrive providers."""
    try:
        parent = folder.resolve()
        while not parent.exists() and parent != parent.parent:
            parent = parent.parent
        get_info = ctypes.WinDLL("cldapi.dll", winmode=0x800).CfGetSyncRootInfoByPath  # LOAD_LIBRARY_SEARCH_SYSTEM32
        get_info.argtypes = [ctypes.c_wchar_p, ctypes.c_int, ctypes.c_void_p, ctypes.c_uint32, ctypes.c_void_p]
        get_info.restype = ctypes.c_long
        info = ctypes.c_int64()  # CF_SYNC_ROOT_BASIC_INFO.SyncRootFileId
        if get_info(str(parent), 0, ctypes.byref(info), ctypes.sizeof(info), None) == 0:
            return True
    except (AttributeError, OSError, RuntimeError, ValueError):
        pass
    return any(folder.is_relative_to(mount) for _, mount in onedrive_roots())


def warn_if_cloud_folder(folder: Path) -> None:
    if is_cloud_folder(folder):
        logger.warning(
            "The VBA project folder is in cloud storage: %s. In File Explorer, right-click the folder, "
            'select "Always keep on this device" and wait for all files to download.',
            folder,
        )
