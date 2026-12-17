"""Folder resolution + list/create.

All public functions take ``(outlook, namespace, **kwargs)`` so they can
run on the bridge thread directly. Internal helpers take ``namespace``
since they don't need the application object.
"""

from __future__ import annotations

from typing import Any

import pythoncom

from outlook_classic_cli.constants import DEFAULT_FOLDER_MAP, OL_FOLDER_INBOX
from outlook_classic_cli.errors import OutlookError, is_disconnect_error


def _safe_get(item: Any, attr: str, default: Any = None) -> Any:
    try:
        return getattr(item, attr)
    except Exception:
        return default


def resolve_folder(namespace: Any, folder: str | None) -> Any:
    """Resolve a folder spec to a MAPIFolder COM object.

    Accepted forms:
      * None / "" -> default Inbox
      * one of the well-known names (``inbox``, ``sent``, ...)
      * a slash-delimited path (``Inbox/Projects/Quinn``), optionally
        prefixed with a store display name.
    """
    if not folder:
        return namespace.GetDefaultFolder(OL_FOLDER_INBOX)

    key = folder.strip().lower()
    if key in DEFAULT_FOLDER_MAP:
        return namespace.GetDefaultFolder(DEFAULT_FOLDER_MAP[key])

    segments = [s for s in folder.replace("\\", "/").split("/") if s]
    if not segments:
        raise OutlookError(f"Invalid folder spec: '{folder}'")

    first = segments[0].lower()
    root = None
    for store in namespace.Stores:
        if store.DisplayName.lower() == first:
            root = store.GetRootFolder()
            segments = segments[1:]
            break
    if root is None:
        root = namespace.GetDefaultFolder(OL_FOLDER_INBOX).Parent

    current = root
    for seg in segments:
        seg_lower = seg.lower()
        match = None
        for sub in current.Folders:
            if sub.Name.lower() == seg_lower:
                match = sub
                break
        if match is None:
            raise OutlookError(
                f"Folder '{seg}' not found under '{current.Name}'. "
                "Use outlook_list_folders to see available paths."
            )
        current = match
    return current


def get_item_by_id(namespace: Any, entry_id: str, store_id: str | None = None) -> Any:
    try:
        if store_id:
            return namespace.GetItemFromID(entry_id, store_id)
        return namespace.GetItemFromID(entry_id)
    except pythoncom.com_error as exc:
        if is_disconnect_error(exc):
            # Outlook itself is gone, not the item — let the bridge see
            # the raw COM error so it reconnects and retries.
            raise
        raise OutlookError(
            f"Item with id '{entry_id}' not found. The id may be stale or "
            "the item may have been deleted."
        ) from exc


def list_folders(outlook: Any, namespace: Any, *, root: str | None = None, max_depth: int = 4) -> list[dict[str, Any]]:
    if root:
        start = resolve_folder(namespace, root)
    else:
        start = namespace.GetDefaultFolder(OL_FOLDER_INBOX).Parent

    out: list[dict[str, Any]] = []

    def walk(folder: Any, path: str, depth: int) -> None:
        items_obj = _safe_get(folder, "Items")
        out.append(
            {
                "name": folder.Name,
                "path": path,
                "item_count": items_obj.Count if items_obj else 0,
                "unread_count": _safe_get(folder, "UnReadItemCount", 0),
                "default_item_type": _safe_get(folder, "DefaultItemType", -1),
            }
        )
        if depth >= max_depth:
            return
        for sub in folder.Folders:
            walk(sub, f"{path}/{sub.Name}", depth + 1)

    walk(start, start.Name, 0)
    return out


def create_folder(outlook: Any, namespace: Any, *, parent: str | None, name: str) -> dict[str, Any]:
    parent_folder = resolve_folder(namespace, parent)
    new_folder = parent_folder.Folders.Add(name)
    return {
        "name": new_folder.Name,
        "path": f"{parent_folder.Name}/{new_folder.Name}",
        "entry_id": new_folder.EntryID,
    }


def _is_default_folder(namespace: Any, folder: Any) -> bool:
    """True if ``folder`` is one of the mailbox's built-in default folders.

    Guards destructive folder operations (rename/move/delete) against
    being pointed at Inbox, Sent Items, Calendar, etc.
    """
    target_id = _safe_get(folder, "EntryID")
    if not target_id:
        return False
    for folder_id in set(DEFAULT_FOLDER_MAP.values()):
        try:
            default_folder = namespace.GetDefaultFolder(folder_id)
        except Exception:
            continue
        if _safe_get(default_folder, "EntryID") == target_id:
            return True
    return False


def _folder_path(folder: Any) -> str:
    parent_name = _safe_get(_safe_get(folder, "Parent"), "Name", "")
    return f"{parent_name}/{folder.Name}" if parent_name else folder.Name


def rename_folder(outlook: Any, namespace: Any, *, folder: str, new_name: str) -> dict[str, Any]:
    target = resolve_folder(namespace, folder)
    if _is_default_folder(namespace, target):
        raise OutlookError("Cannot rename a default folder.")
    entry_id = target.EntryID
    target.Name = new_name
    # Outlook applies the rename immediately server-side, but the proxy
    # object we just wrote through can still report the pre-rename value
    # if read back on the same reference — re-fetch by id to be sure.
    renamed = namespace.GetFolderFromID(entry_id)
    return {
        "status": "renamed",
        "entry_id": renamed.EntryID,
        "name": renamed.Name,
        "path": _folder_path(renamed),
    }


def move_folder(outlook: Any, namespace: Any, *, folder: str, target_parent: str) -> dict[str, Any]:
    source = resolve_folder(namespace, folder)
    if _is_default_folder(namespace, source):
        raise OutlookError("Cannot move a default folder.")
    entry_id = source.EntryID
    destination = resolve_folder(namespace, target_parent)
    # Folder.MoveTo (unlike MailItem.Move) doesn't return the moved
    # folder — re-fetch it by id, which is stable across the move.
    source.MoveTo(destination)
    moved = namespace.GetFolderFromID(entry_id)
    return {
        "status": "moved",
        "entry_id": moved.EntryID,
        "name": moved.Name,
        "path": _folder_path(moved),
    }


def delete_folder(outlook: Any, namespace: Any, *, folder: str) -> dict[str, Any]:
    target = resolve_folder(namespace, folder)
    if _is_default_folder(namespace, target):
        raise OutlookError("Cannot delete a default folder.")
    name = target.Name
    path = _folder_path(target)
    target.Delete()
    return {"status": "deleted", "name": name, "path": path}


def empty_folder(outlook: Any, namespace: Any, *, folder: str) -> dict[str, Any]:
    target = resolve_folder(namespace, folder)
    items = target.Items
    deleted_count = 0
    for i in range(items.Count, 0, -1):
        items.Item(i).Delete()
        deleted_count += 1
    return {"status": "emptied", "path": target.Name, "deleted_count": deleted_count}
