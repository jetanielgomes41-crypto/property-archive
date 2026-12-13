"""Launcher. Loads newer program files from the 'update' folder when there are any, then starts archive.py.

An update is used only when its BUILD.txt is newer than the build of this program, so a forgotten old
update can never replace newer code. If any update file fails to load, all of them are ignored and the
built-in files are used.
"""
import importlib.util
import json
import os
import sys

if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(sys.executable)
    if sys.platform == "darwin":
        APP_DIR = os.path.expanduser("~/Library/Application Support/PropertyArchive")
    elif os.name == "nt":                # same place as core.APP_DIR: the downloaded folder is never written to
        APP_DIR = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local"),
                               "Programs", "PropertyArchive")
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
UPDATE_DIR = os.path.join(APP_DIR, "update")
MODULES = ("core", "lookup", "readers", "contracts", "agreements", "archive")       # load order: each one may import the ones before

try:
    from build_info import BUILD
except ImportError:
    BUILD = "0"


def flatten_update():
    """Windows 'Extract All' puts the files in a folder named after the zip. Move them up to where they belong."""
    import shutil
    try:
        if os.path.exists(os.path.join(UPDATE_DIR, "BUILD.txt")):
            return
        subs = [d for d in os.listdir(UPDATE_DIR) if os.path.isdir(os.path.join(UPDATE_DIR, d))]
        inner = [d for d in subs if os.path.exists(os.path.join(UPDATE_DIR, d, "BUILD.txt"))]
        if len(inner) != 1:
            return
        src = os.path.join(UPDATE_DIR, inner[0])
        for name in os.listdir(src):
            a, b = os.path.join(src, name), os.path.join(UPDATE_DIR, name)
            if os.path.isdir(b):
                shutil.rmtree(b, ignore_errors=True)
            elif os.path.exists(b):
                os.remove(b)
            shutil.move(a, b)
        shutil.rmtree(src, ignore_errors=True)
    except OSError:
        pass


def read_update_build():
    try:
        with open(os.path.join(UPDATE_DIR, "BUILD.txt"), encoding="utf-8") as f:
            return f.read().strip()
    except OSError:
        return ""


def load_updates():
    status = {"build": BUILD, "update": "", "active": False, "files": [], "note": ""}
    try:
        os.makedirs(UPDATE_DIR, exist_ok=True)
    except OSError:
        return status
    flatten_update()
    ub = read_update_build()
    status["update"] = ub
    has_files = any(os.path.exists(os.path.join(UPDATE_DIR, m + ".py")) for m in MODULES) or \
        os.path.isdir(os.path.join(UPDATE_DIR, "templates")) or os.path.isdir(os.path.join(UPDATE_DIR, "static"))
    if not has_files:
        return status
    if not ub:
        status["note"] = "no_build_file"
        return status
    if ub <= BUILD:
        status["note"] = "older"
        return status
    loaded = []
    try:
        for name in MODULES:
            f = os.path.join(UPDATE_DIR, name + ".py")
            if os.path.exists(f):
                spec = importlib.util.spec_from_file_location(name, f)
                mod = importlib.util.module_from_spec(spec)
                sys.modules[name] = mod
                loaded.append(name)
                spec.loader.exec_module(mod)
    except Exception as e:                 # a broken update must never stop the program
        for name in loaded:
            sys.modules.pop(name, None)
        print("update ignored:", repr(e), flush=True)
        status["note"] = "broken"
        return status
    status.update(active=True, files=loaded)
    return status


def start():
    # The update's own files must know they are the update while they load, so this is set before and after.
    os.environ["PROPERTY_ARCHIVE_STATUS"] = json.dumps({"build": BUILD, "update": read_update_build(), "active": True})
    os.environ["PROPERTY_ARCHIVE_UPDATE_DIR"] = UPDATE_DIR
    status = load_updates()
    os.environ["PROPERTY_ARCHIVE_STATUS"] = json.dumps(status)
    os.environ["PROPERTY_ARCHIVE_UPDATE_DIR"] = UPDATE_DIR if status["active"] else ""
    import archive
    archive.main()


if __name__ == "__main__":
    start()
