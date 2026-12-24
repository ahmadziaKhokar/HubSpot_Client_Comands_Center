#!/usr/bin/env python3
"""HubSpot workspace core.

Stdlib-only CLI shared by the bash wrappers (bin/hub, bin/nag) and by the
GTK task UI (bin/hubui.py).
"""
import argparse
import datetime
import fcntl
import json
import os
import subprocess
import sys
import time

# Self-contained by default: the dashboard's own root is the parent of bin/.
# Override with HUBSPOT_WORKSPACE env var or a local (git-ignored) .workspace-path
# file so the same code can drive a live workspace without hardcoding paths.
def resolve_workspace():
    env = os.environ.get("HUBSPOT_WORKSPACE")
    if env and env.strip():
        return os.path.expanduser(env.strip())
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    cfg = os.path.join(root, ".workspace-path")
    if os.path.isfile(cfg):
        try:
            with open(cfg, "r", encoding="utf-8") as f:
                line = f.read().strip()
            if line:
                return os.path.expanduser(line)
        except OSError:
            pass
    return root


WORKSPACE = resolve_workspace()
CLIENTS_DIR = os.path.join(WORKSPACE, "clients")
TASKS_FILE = os.path.join(WORKSPACE, "tasks.json")
ROUTINE_FILE = os.path.join(WORKSPACE, "config", "routine.md")
STATE_DIR = os.path.join(WORKSPACE, ".state")
LOGS_DIR = os.path.join(WORKSPACE, "logs", "daily")
TRACKER_FILE = os.path.join(WORKSPACE, "WORKSPACE_TRACKER.md")


# ---------------------------------------------------------------- utilities

def today_str():
    return datetime.date.today().isoformat()


def atomic_write(path, text):
    tmp = "%s.tmp" % path
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(text)
    os.replace(tmp, path)


# ---------------------------------------------------------------- tasks

def load_tasks():
    if not os.path.exists(TASKS_FILE):
        return []
    try:
        with open(TASKS_FILE, "r", encoding="utf-8") as f:
            return json.load(f).get("tasks", [])
    except Exception:
        return []


def save_tasks(tasks):
    atomic_write(TASKS_FILE, json.dumps({"version": 1, "tasks": tasks}, indent=2) + "\n")


def next_task_id():
    # Use the highest existing numeric id so deleting a task cannot reuse an id.
    mx = 0
    for t in load_tasks():
        v = str(t.get("id", ""))
        if v.startswith("t-") and v[2:].isdigit():
            mx = max(mx, int(v[2:]))
    return "t-%04d" % (mx + 1)


def task_add(title, client, status, priority, due, blocker=None):
    tasks = load_tasks()
    t = {
        "id": next_task_id(),
        "title": title,
        "client": client,
        "status": status,
        "priority": priority,
        "created": datetime.datetime.now().isoformat(),
        "started": datetime.datetime.now().isoformat() if status == "progress" else None,
        "done": datetime.datetime.now().isoformat() if status == "done" else None,
        "due": due,
        "blocker": blocker,
        "notes": "",
    }
    tasks.append(t)
    save_tasks(tasks)
    sync_tracker()
    return t


def task_move(task_id, status, blocker=None):
    tasks = load_tasks()
    for t in tasks:
        if t["id"] == task_id:
            t["status"] = status
            now = datetime.datetime.now().isoformat()
            if status == "progress" and not t.get("started"):
                t["started"] = now
            if status == "done" and not t.get("done"):
                t["done"] = now
            if blocker:
                t["blocker"] = blocker
            elif status != "blocked":
                t["blocker"] = None
            save_tasks(tasks)
            sync_tracker()
            return True
    return False


def task_reorder(task_id, before_id=None, status=None, blocker=None):
    """Move a task to a new position/status, persisting order in tasks.json."""
    tasks = load_tasks()
    current = next((t.get("status") for t in tasks if t.get("id") == task_id), None)
    if current is None:
        return False
    if status is not None and status != current:
        task_move(task_id, status, blocker)
        tasks = load_tasks()
    item = next(t for t in tasks if t.get("id") == task_id)
    if blocker is not None:
        item["blocker"] = blocker
    tasks = [t for t in tasks if t.get("id") != task_id]
    if before_id:
        idx = next((i for i, t in enumerate(tasks) if t.get("id") == before_id), None)
    else:
        idx = None
    if idx is None:
        # Append after the last task with the same status (keeps columns grouped).
        last = -1
        for i, t in enumerate(tasks):
            if t.get("status") == item.get("status"):
                last = i
        idx = last + 1 if last >= 0 else len(tasks)
    tasks.insert(idx, item)
    save_tasks(tasks)
    sync_tracker()
    return True


def task_delete(task_id):
    tasks = load_tasks()
    kept = [t for t in tasks if t.get("id") != task_id]
    if len(kept) == len(tasks):
        return False
    save_tasks(kept)
    sync_tracker()
    return True


# ---------------------------------------------------------------- status docs

def parse_frontmatter(content):
    if not content.startswith("---"):
        return {}, content
    parts = content.split("---", 2)
    if len(parts) < 3:
        return {}, content
    fm = {}
    for line in parts[1].strip().splitlines():
        if ":" in line:
            k, v = line.split(":", 1)
            fm[k.strip()] = v.strip()
    return fm, parts[2]


def client_status(name):
    path = os.path.join(CLIENTS_DIR, name, "CLIENT_STATUS.md")
    if not os.path.exists(path):
        return None
    with open(path, "r", encoding="utf-8") as f:
        fm, body = parse_frontmatter(f.read())
    info = {"slug": name, "fm": fm, "body": body}
    info["phase"] = fm.get("phase", "initial-setup")
    info["status"] = fm.get("status", "todo")
    info["portal"] = fm.get("portal", "unknown")
    try:
        info["blockers"] = int(fm.get("blockers", "0"))
    except ValueError:
        info["blockers"] = 0
    info["updated"] = fm.get("updated", "N/A")
    return info


def clients_status():
    out = []
    if not os.path.isdir(CLIENTS_DIR):
        return out
    for name in sorted(os.listdir(CLIENTS_DIR)):
        info = client_status(name)
        if info:
            out.append(info)
    return out


# ---------------------------------------------------------------- routine + checklist

def load_routine():
    if not os.path.exists(ROUTINE_FILE):
        return ["Check Email", "Check Slack", "Review Client Dashboard",
                "Update Status Docs", "Follow Up with Blocked Clients"]
    items = []
    with open(ROUTINE_FILE, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line.startswith("- [ ]") or line.startswith("- [x]"):
                items.append(line[5:].strip())
    return items


def load_checklist_state():
    state = {}
    path = os.path.join(STATE_DIR, "%s.json" % today_str())
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                state = json.load(f)
        except Exception:
            state = {}
    return state


def is_checklist_complete():
    items = load_routine()
    state = load_checklist_state()
    return all(state.get("check_%d" % (i + 1), {}).get("done", False) for i in range(len(items)))


def check_item(num, done=True):
    items = load_routine()
    if num < 1 or num > len(items):
        return False
    state = load_checklist_state()
    os.makedirs(STATE_DIR, exist_ok=True)
    state["check_%d" % num] = {
        "done": bool(done),
        "time": datetime.datetime.now().strftime("%H:%M:%S") if done else None,
    }
    atomic_write(os.path.join(STATE_DIR, "%s.json" % today_str()), json.dumps(state))
    return True


def checklist_state_rows():
    items = load_routine()
    state = load_checklist_state()
    rows = []
    for i, title in enumerate(items):
        done = state.get("check_%d" % (i + 1), {}).get("done", False)
        rows.append((i + 1, title, bool(done)))
    return rows


# ---------------------------------------------------------------- tracker + daily log

def sync_tracker():
    lines = [
        "# Workspace Tracker — All Clients",
        "",
        "Master log of every task across all clients. Auto-synced by `bin/hub.py`.",
        "",
        "---",
        "",
        "## Client Overview",
        "",
        "| Client | Phase | Status | Portal | Blockers | Updated |",
        "|---|---|---|---|---|---|",
    ]
    for c in clients_status():
        lines.append("| `%s` | %s | %s | %s | %s | %s |" % (
            c["slug"], c["phase"], c["status"], c["portal"], c["blockers"], c["updated"]))
    lines += [
        "",
        "---",
        "",
        "## Task Queue & Ongoing Work",
        "",
        "| ID | Client | Title | Status | Priority | Blocker / Notes |",
        "|---|---|---|---|---|---|",
    ]
    for t in load_tasks():
        blk = t.get("blocker") or t.get("notes") or "—"
        lines.append("| `%s` | `%s` | %s | %s | %s | %s |" % (
            t["id"], t["client"], t["title"], t["status"], t["priority"], blk))
    lines += [
        "",
        "---",
        "",
        "## Cross-Client Blockers",
        "",
        "| Client | Task | Reason | Since |",
        "|---|---|---|---|",
    ]
    blockers = [t for t in load_tasks() if t["status"] == "blocked"]
    if blockers:
        for t in blockers:
            lines.append("| `%s` | %s | %s | %s |" % (
                t["client"], t["title"], t.get("blocker", "—"), t["created"][:10]))
    else:
        lines.append("| — | none | — | — |")
    atomic_write(TRACKER_FILE, "\n".join(lines) + "\n")


def generate_daily_log():
    t = today_str()
    os.makedirs(LOGS_DIR, exist_ok=True)
    rows = checklist_state_rows()
    done_n = sum(1 for r in rows if r[2])
    lines = [
        "# Daily Log — %s" % t,
        "",
        "Routine Checklist: %d/%d done" % (done_n, len(rows)),
        "",
        "## Checklist",
    ]
    for r in rows:
        lines.append("- [%s] %s" % ("x" if r[2] else " ", r[1]))
    lines += ["", "## Clients Snapshot"]
    lines += ["", "| Client | Phase | Status | Blockers |"]
    for c in clients_status():
        lines.append("| `%s` | %s | %s | %s |" % (c["slug"], c["phase"], c["status"], c["blockers"]))
    lines += ["", "## Active Tasks Today"]
    lines += ["", "| ID | Client | Title | Status |"]
    for tk in load_tasks():
        lines.append("| `%s` | `%s` | %s | %s |" % (tk["id"], tk["client"], tk["title"], tk["status"]))
    atomic_write(os.path.join(LOGS_DIR, "%s.md" % t), "\n".join(lines) + "\n")


# ---------------------------------------------------------------- output helpers

def notify(title, body, urgent=False):
    args = ["notify-send", "-a", "HubSpot Workspace"]
    if urgent:
        args += ["-u", "critical"]
    args += [title, body]
    try:
        subprocess.run(args, capture_output=True, timeout=8)
    except Exception:
        pass


def print_dashboard():
    rows = checklist_state_rows()
    done_n = sum(1 for r in rows if r[2])
    print("=== HUBSPOT WORKSPACE DASHBOARD — %s ===" % today_str())
    print("Daily Checklist: [%d/%d Done]" % (done_n, len(rows)))
    for r in rows:
        print("  [%s] %d. %s" % ("x" if r[2] else " ", r[0], r[1]))
    print("--- Clients Status ---")
    for c in clients_status():
        print("  %s | %s | phase=%s | blockers=%s | updated=%s" % (
            c["slug"], c["status"], c["phase"], c["blockers"], c["updated"]))
    print("--- Tasks Queue ---")
    for t in load_tasks():
        print("  [%s] %s (%s) %s" % (t["status"], t["id"], t["client"], t["title"]))
        if t.get("blocker"):
            print("    └ Blocker: %s" % t["blocker"])


# ---------------------------------------------------------------- nag

def is_weekday():
    return datetime.datetime.now().weekday() < 5


def cmd_nag():
    now = datetime.datetime.now()
    if not is_weekday():
        return
    if now.hour < 15:
        return
    rows = checklist_state_rows()
    if all(r[2] for r in rows):
        return
    lock_path = os.path.join(STATE_DIR, "nag.lock")
    os.makedirs(STATE_DIR, exist_ok=True)
    lock = open(lock_path, "w")
    fcntl.flock(lock, fcntl.LOCK_EX)
    try:
        minutes_since = (now.hour * 60 + now.minute) - (15 * 60)
        round_no = 1 + max(0, minutes_since // 15)
        title = "Daily checks: %d of %d done" % (sum(1 for r in rows if r[2]), len(rows))
        if round_no < 3:
            body = "%d of %d done. Reminders repeat until all are confirmed." % (
                sum(1 for r in rows if r[2]), len(rows))
            notify(title, body, urgent=(round_no >= 2))
        else:
            modal_loop(rows)
    finally:
        fcntl.flock(lock, fcntl.LOCK_UN)
        lock.close()


def zenity_question(title, question):
    try:
        res = subprocess.run(
            ["zenity", "--question", "--title", title, "--text", question],
            capture_output=True, text=True, timeout=30)
        return res.returncode == 0
    except Exception:
        return False


def modal_loop(rows):
    """Truly unskippable: ask each incomplete item until all are done or midnight."""
    while True:
        now = datetime.datetime.now()
        if now.date().isoformat() != today_str():
            return
        incomplete = [r for r in rows if not r[2]]
        if not incomplete:
            notify("Daily checks complete", "All checks are done. Reminders stopped.")
            return
        for r in incomplete:
            if zenity_question("Check item %d" % r[0], "Check '%s' now?" % r[1]):
                check_item(r[0], True)
        time.sleep(10)


# ---------------------------------------------------------------- CLI

def main(argv=None):
    parser = argparse.ArgumentParser(prog="hub")
    sub = parser.add_subparsers(dest="cmd")
    sub.add_parser("dashboard")
    sub.add_parser("sync-tracker")
    sub.add_parser("daily")
    p_check = sub.add_parser("check")
    p_check.add_argument("num", type=int)
    p_add = sub.add_parser("task-add")
    p_add.add_argument("title")
    p_add.add_argument("client", nargs="?", default="hubbase")
    p_add.add_argument("--status", default="queue")
    p_add.add_argument("--priority", default="normal")
    p_add.add_argument("--due", default=None)
    p_move = sub.add_parser("task-move")
    p_move.add_argument("task_id")
    p_move.add_argument("status")
    p_move.add_argument("--blocker", default=None)
    sub.add_parser("nag")
    sub.add_parser("today")
    sub.add_parser("ui")
    sub.add_parser("web")
    sub.add_parser("nag-status")
    args = parser.parse_args(argv)

    cmd = args.cmd or "dashboard"
    if cmd == "dashboard":
        print_dashboard()
    elif cmd == "sync-tracker":
        sync_tracker()
    elif cmd == "daily":
        generate_daily_log()
    elif cmd == "nag-status":
        import json as _json
        rows = checklist_state_rows()
        print(_json.dumps({
            "remaining": [r[1] for r in rows if not r[2]],
            "total": len(rows),
            "tasks": load_tasks(),
            "clients": clients_status(),
        }, indent=2))
    elif cmd == "check":
        check_item(args.num, True)
    elif cmd == "task-add":
        due = args.due or today_str()
        task_add(args.title, args.client, args.status, args.priority, due, getattr(args, "blocker", None))
    elif cmd == "task-move":
        task_move(args.task_id, args.status, args.blocker)
    elif cmd == "nag":
        cmd_nag()
    elif cmd == "today":
        for r in checklist_state_rows():
            print("  [%s] %d. %s" % ("x" if r[2] else " ", r[0], r[1]))
        print("--- Tasks due today ---")
        for t in load_tasks():
            if t["due"] == today_str():
                print("  [%s] %s — %s" % (t["status"], t["id"], t["title"]))
    elif cmd == "ui":
        import os as _os
        import sys as _sys
        _os.execv(_sys.executable, [_sys.executable, os.path.join(os.path.dirname(__file__), "hubui.py")])
    elif cmd == "web":
        import os as _os
        import sys as _sys
        _os.execv(_sys.executable, [_sys.executable, os.path.join(os.path.dirname(__file__), "hubweb.py")])


if __name__ == "__main__":
    main()
