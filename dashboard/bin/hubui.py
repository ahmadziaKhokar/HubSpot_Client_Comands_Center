#!/usr/bin/env python3
"""GTK4/libadwaita task UI for the HubSpot workspace.

Imports all logic from hub.py (same directory).
"""
import os
import sys

import gi

gi.require_version("Gtk", "4.0")
gi.require_version("Adw", "1")

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import hub  # noqa: E402

from gi.repository import Gtk, Adw, Gio  # noqa: E402

STATUS_LABELS = {
    "queue": "Queue",
    "next": "Next",
    "progress": "In Progress",
    "done": "Done",
    "blocked": "Blocked",
}

STATUS_CLASSES = {
    "queue": "status-queue",
    "next": "status-next",
    "progress": "status-progress",
    "done": "status-done",
    "blocked": "status-blocked",
}


class HubApp(Adw.Application):
    def __init__(self):
        super().__init__(application_id="dev.hubspot.workspace")

    def do_activate(self):
        win = MainWindow(application=self)
        win.present()


class MainWindow(Gtk.ApplicationWindow):
    def __init__(self, application):
        super().__init__(application=application, title="HubSpot Workspace — Tasks")
        self.set_default_size(1000, 640)
        self._build()
        self._reload()

    # ---------------------------------------------------------------- layout

    def _build(self):
        container = Gtk.Box(orientation=Gtk.Orientation.VERTICAL)

        title_lbl = Gtk.Label(label="HubSpot Workspace — Tasks")
        container.append(title_lbl)

        box = Gtk.Box(orientation=Gtk.Orientation.HORIZONTAL)

        self._sidebar = Gtk.Box(orientation=Gtk.Orientation.VERTICAL)
        self._sidebar.set_hexpand(True)
        self._sidebar.set_size_request(240, 0)

        self._main_scroll = Gtk.ScrolledWindow()
        self._main_scroll.set_hexpand(True)
        self._main_box = Gtk.Box(orientation=Gtk.Orientation.VERTICAL)
        self._main_scroll.set_child(self._main_box)

        box.append(self._sidebar)
        box.append(self._main_scroll)

        container.append(box)
        self.set_child(container)

        # live-reload on tasks.json change
        path = hub.TASKS_FILE
        monitor = Gio.File.new_for_path(path).monitor_file(Gio.FileMonitorFlags.NONE, None)
        monitor.connect("changed", self._on_tasks_changed)

        # sidebar: daily checks
        checklist_box = Gtk.Box(orientation=Gtk.Orientation.VERTICAL)
        checklist_box.append(Gtk.Label(label="Daily Checks"))
        for i, (num, title, done) in enumerate(hub.checklist_state_rows()):
            cb = Gtk.CheckButton(label=title, active=done)
            cb.connect("toggled", lambda w, n=num: hub.check_item(n, bool(w.get_active())))
            checklist_box.append(cb)
        self._sidebar.append(checklist_box)

        # sidebar: clients
        client_box = Gtk.Box(orientation=Gtk.Orientation.VERTICAL)
        client_box.append(Gtk.Label(label="Clients"))
        listbox = Gtk.ListBox()
        listbox.set_selection_mode(Gtk.SelectionMode.NONE)
        all_row = Gtk.ListBoxRow()
        all_row.set_child(Gtk.Label(label="All Clients"))
        listbox.append(all_row)
        for c in hub.clients_status():
            row = Gtk.ListBoxRow()
            row.set_child(Gtk.Label(label=c["slug"]))
            listbox.append(row)
        client_box.append(listbox)
        self._sidebar.append(client_box)

    def _on_tasks_changed(self, monitor, path, was_modified):
        self._reload()

    # ---------------------------------------------------------------- reload

    def _reload(self):
        while self._main_box.get_first_child() is not None:
            self._main_box.remove(self._main_box.get_first_child())
        for t in hub.load_tasks():
            self._add_task_row(t)

    def _add_task_row(self, t):
        row = Adw.ActionRow()
        row.set_title(t["title"])
        row.set_subtitle(self._row_subtitle(t))
        row.add_css_class(STATUS_CLASSES.get(t["status"], "status-unknown"))

        btn = Gtk.Button(label="Move")
        btn.connect("clicked", lambda b, tid=t["id"]: self._on_move(tid))
        row.add_suffix(btn)

        self._main_box.append(row)

    def _row_subtitle(self, t):
        parts = [t["client"]]
        if t.get("status") == "progress" and t.get("started"):
            parts.append("started %s" % t["started"][:16])
        if t["status"] == "done" and t.get("done"):
            parts.append("done %s" % t["done"][:16])
        if t.get("blocker"):
            parts.append("blocked: %s" % t["blocker"])
        if t["due"]:
            parts.append("due %s" % t["due"])
        return " · ".join(parts)

    def _on_move(self, task_id):
        dlg = StatusDialog(task_id, self)
        dlg.present()


class StatusDialog(Adw.Window):
    def __init__(self, task_id, parent):
        super().__init__(title="Move Task")
        if parent is not None:
            self.set_transient_for(parent)
        self.set_default_size(360, 240)
        self.set_modal(True)
        self.task_id = task_id
        self._tasks = [t for t in hub.load_tasks() if t["id"] == task_id]
        self._current = self._tasks[0]["status"] if self._tasks else "queue"
        self._choice = self._current
        self._build()

    def _build(self):
        box = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=8)
        order = [s for s in STATUS_LABELS if s != "blocked"]
        if self._current not in order:
            order.append(self._current)
        tbs = []
        for s in order:
            tb = Gtk.ToggleButton(label=STATUS_LABELS.get(s, s.capitalize()))
            tb.set_active(s == self._current)
            tb.connect("toggled", lambda w, s=s: setattr(self, "_choice", s))
            tbs.append(tb)
            box.append(tb)
        for tb in tbs[1:]:
            tb.set_group(tbs[0])
        add_btn = Gtk.Button(label="Apply", valign=Gtk.Align.CENTER)
        cancel_btn = Gtk.Button(label="Cancel", valign=Gtk.Align.CENTER)
        add_btn.connect("clicked", self._on_apply)
        cancel_btn.connect("clicked", self.close)
        hbox = Gtk.Box(spacing=6)
        hbox.append(cancel_btn)
        hbox.append(add_btn)
        box.append(hbox)
        self.set_child(box)

    def _on_apply(self, button):
        if getattr(self, "_choice", None):
            hub.task_move(self.task_id, self._choice)
            self.close()


def main():
    app = HubApp()
    app.run(None)


if __name__ == "__main__":
    main()
