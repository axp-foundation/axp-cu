import base64, copy, hashlib, io, json, os, re, shutil, signal, subprocess, sys, tempfile, time, zipfile
import xml.etree.ElementTree as ET

def fail(msg):
    sys.stderr.write(msg + "\n")
    sys.exit(1)

def namespaces(xml_bytes):
    seen = {}
    for _, (prefix, uri) in ET.iterparse(io.BytesIO(xml_bytes), events=("start-ns",)):
        seen.setdefault(prefix, uri)
    return seen

def to_xml(root, orig_bytes):
    # ElementTree drops declarations that only attribute values such as mc:Ignorable use,
    # and Office refuses a file without them.
    seen = namespaces(orig_bytes)
    for prefix, uri in seen.items():
        try:
            ET.register_namespace(prefix, uri)
        except ValueError:
            pass
    text = ET.tostring(root, encoding="unicode")
    tag = text[: text.index(">")]
    missing = "".join(
        f' xmlns:{p}="{u.replace("&", "&amp;").replace(chr(34), "&quot;")}"'
        for p, u in seen.items()
        if p and p != "xml" and f" xmlns:{p}=" not in tag
    )
    at = re.match(r"<[^\s/>]+", text).end()
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    return (head + text[:at] + missing + text[at:]).encode("utf-8")

def libreoffice_pids():
    try:
        pg = subprocess.run(["pgrep", "-f", "soffice.bin"], capture_output=True, text=True)
    except OSError:
        return []
    return [int(p) for p in pg.stdout.split() if p.isdigit()]

def running(pid):
    try:
        os.kill(pid, 0)
        return True
    except OSError:
        return False

def close_libreoffice(lock_path):
    pids = libreoffice_pids()
    for pid in pids:
        try:
            os.kill(pid, signal.SIGTERM)
        except OSError:
            pass
    deadline = time.time() + 5.0
    while any(running(p) for p in pids):
        if time.time() > deadline:
            fail("LibreOffice has the file open and did not close; the file was not changed")
        time.sleep(0.1)
    if os.path.lexists(lock_path):
        try:
            os.remove(lock_path)
        except OSError:
            pass

payload = json.loads(base64.b64decode(sys.argv[2]).decode("utf-8"))
path = os.path.abspath(payload["path"])
edits = payload["edits"]
reopen = payload.get("reopen")
if not os.path.isfile(path):
    fail(f"file not found: {path}")
if not zipfile.is_zipfile(path):
    fail(f"invalid Office file (not a zip archive): {path}")
lock_path = os.path.join(os.path.dirname(path), f".~lock.{os.path.basename(path)}#")
before = os.stat(path)
# Read at once: Windows cannot replace a file that is still open.
with open(path, "rb") as f:
    original = io.BytesIO(f.read())

def save(zin, changed, removed=()):
    """Writes the new archive, then puts it in place of the file in one step."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zout:
        for info in zin.infolist():
            if info.filename not in removed:
                data = changed.get(info.filename)
                if data is None:
                    data = zin.read(info.filename)
                zout.writestr(info, data, compress_type=info.compress_type)
    data = buf.getvalue()
    # A link stays a link: the file that it points to is replaced.
    target = os.path.realpath(path)
    fd, tmp = tempfile.mkstemp(prefix=".axp_office_", dir=os.path.dirname(target))
    try:
        with os.fdopen(fd, "wb") as out:
            out.write(data)
            out.flush()
            os.fsync(out.fileno())
        try:
            os.chown(tmp, before.st_uid, before.st_gid)
        except (OSError, AttributeError):
            pass
        shutil.copymode(target, tmp)
        # Only now, when nothing about the edit can fail any more.
        had_lock = os.path.lexists(lock_path)
        if had_lock:
            close_libreoffice(lock_path)
        now = os.stat(path)
        if (now.st_mtime_ns, now.st_size) != (before.st_mtime_ns, before.st_size):
            fail("the file was changed by another program during the edit; try again")
        os.replace(tmp, target)
    finally:
        if os.path.lexists(tmp):
            os.remove(tmp)
    with open(path, "rb") as f:
        verified = hashlib.sha256(f.read()).digest() == hashlib.sha256(data).digest()
    return had_lock, verified

def finish(saved, result, recalc_save=False):
    had_lock, verified = saved
    reopened = False
    if (reopen if reopen is not None else had_lock) and shutil.which("libreoffice"):
        proc = subprocess.Popen(
            ["libreoffice", "--norestore", path],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            start_new_session=True,
        )
        deadline = time.time() + 5.0
        while time.time() < deadline:
            if os.path.lexists(lock_path) or proc.poll() is not None:
                break
            time.sleep(0.1)
        reopened = True
        if recalc_save and shutil.which("xdotool"):
            time.sleep(0.4)
            # Only the window of this file gets the keys.
            name = re.escape(os.path.basename(path))
            try:
                subprocess.run(
                    ["xdotool", "search", "--sync", "--onlyvisible", "--name", name,
                     "windowfocus", "--sync", "key", "ctrl+s"],
                    capture_output=True,
                    timeout=5,
                )
            except subprocess.TimeoutExpired:
                pass
    after = os.stat(path)
    print(json.dumps({
        "ok": True,
        "result": {"path": path, "edits_applied": len(edits), **result},
        "verification": {
            "verified": verified,
            "before_mtime_ns": before.st_mtime_ns,
            "after_mtime_ns": after.st_mtime_ns,
            "after_size_bytes": after.st_size,
            "reopened": reopened,
        },
    }, separators=(",", ":")))

