import gc
import tkinter as tk
from types import SimpleNamespace
import weakref

from core.windows import TaskbarApp
from ui.picker import ProcessPicker


def test_picker_multiselect_survives_filter_refresh_and_closed_window():
    root = tk.Tk()
    root.withdraw()
    apps = [TaskbarApp("a.exe", "Alpha", ()), TaskbarApp("b.exe", "Beta", ())]
    dialog = ProcessPicker(root, provider=lambda: apps)
    try:
        dialog.toggle(apps[0])
        dialog.var_q.set("Beta")
        dialog.render()
        dialog.toggle(apps[1])
        apps.pop(0)
        dialog.reload()
        assert set(dialog.selected) == {"a.exe", "b.exe"}
        dialog.on_ok()
        assert dialog.result == ["a.exe", "b.exe"]
    finally:
        if not dialog._closed:
            dialog.on_cancel()
        root.destroy()


def test_picker_existing_targets_disabled_and_cancel_does_not_add():
    root = tk.Tk()
    root.withdraw()
    dialog = ProcessPicker(root, existing=["A.exe"],
                           provider=lambda: [TaskbarApp("a.exe", "Alpha", ())])
    try:
        buttons = [c for c in dialog.grid_frame.winfo_children() if isinstance(c, tk.Button)]
        assert str(buttons[0]["state"]) == "disabled"
        assert str(dialog.btn_ok["state"]) == "disabled"
        dialog.on_cancel()
        assert dialog.result is None
    finally:
        if not dialog._closed:
            dialog.on_cancel()
        root.destroy()


def test_picker_reuses_cards_and_updates_title_action_order_and_photos():
    root = tk.Tk()
    root.withdraw()
    apps = [TaskbarApp("a.exe", "Alpha", ()), TaskbarApp("b.exe", "Beta", ())]
    dialog = ProcessPicker(root, provider=lambda: apps)
    try:
        a, b = dialog._cards["a.exe"], dialog._cards["b.exe"]
        dialog.reload()
        a.invoke()
        assert dialog._cards == {"a.exe": a, "b.exe": b}
        assert "已选择" in a["text"]
        apps[1] = TaskbarApp("b.exe", "Aardvark", ())
        dialog.reload()
        assert dialog._cards["b.exe"] is b and b["text"].startswith("Aardvark")
        assert int(b.grid_info()["column"]) == 0 and int(a.grid_info()["column"]) == 1
        b.invoke()
        assert dialog.names["b.exe"] == "Aardvark"
        apps.pop(0)
        dialog.reload()
        assert not a.winfo_exists() and set(dialog._photos) == {"b.exe"}
        assert set(dialog.selected) == {"a.exe", "b.exe"}
    finally:
        dialog.on_cancel()
        root.destroy()


def test_picker_refresh_sleeps_when_hidden_and_ignores_child_map_events():
    root = tk.Tk()
    root.withdraw()
    dialog = ProcessPicker(root, provider=lambda: [])
    try:
        top, child = SimpleNamespace(widget=dialog), SimpleNamespace(widget=dialog.entry)
        dialog._shown(top)
        refresh = dialog._refresh_job
        assert refresh
        dialog._hidden(child)
        assert dialog._refresh_job == refresh
        dialog._hidden(top)
        assert dialog._refresh_job is None
        dialog._shown(child)
        assert dialog._refresh_job is None
        dialog._shown(top)
        assert dialog._refresh_job and dialog._refresh_job != refresh
    finally:
        dialog.on_cancel()
        root.destroy()


def test_repeated_picker_close_releases_tcl_images_traces_and_pending_filters():
    root = tk.Tk()
    root.withdraw()
    refs = []
    try:
        for _ in range(5):
            dialog = ProcessPicker(root, provider=lambda: [TaskbarApp("a.exe", "Alpha", ())])
            refs.append(weakref.ref(dialog))
            photo = str(dialog._photos["a.exe"])
            dialog.var_q.set("Alpha")
            first = dialog._filter_job
            dialog.render()
            dialog.var_q.set("Beta")
            second = dialog._filter_job
            dialog.on_cancel()
            assert not dialog.var_q.trace_info()
            assert photo not in root.tk.call("image", "names")
            assert not {first, second}.intersection(root.tk.call("after", "info"))
            del dialog
        gc.collect()
        assert all(ref() is None for ref in refs)
    finally:
        root.destroy()
