# -*- coding: utf-8 -*-
"""Temporary acceptance script: checks the "open program install folder" context menu entry.
    What it does: without starting the whole window (so the running instance keeps its tray icon) it verifies
    1) the result of program_install_dir()
    2) BoxIcon._open_install_dir really opens the target folder
    3) contextMenuEvent really adds this entry, placed after the "open containing folder" one"""
import os
import sys
import subprocess

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, r"D:\zuomianshouna\src")

import desk_organizer

desktop = os.path.join(os.environ["USERPROFILE"], "Desktop")
main_shortcut = os.path.join(desktop, "桌面收纳盒.lnk")
expected = r"D:\zuomianshouna\发布\桌面收纳盒-v1.0.12-用户版"
install_dir_menu_text = "⚙ 打开程序所在安装目录"

failures = 0


def check(name, condition, detail=""):
    global failures
    if condition:
        print("PASS " + name + (" " + detail if detail else ""))
    else:
        failures += 1
        print("FAIL " + name + (" " + detail if detail else ""))


check("lnk 解析出安装目录", desk_organizer.program_install_dir(main_shortcut) == expected, desk_organizer.program_install_dir(main_shortcut))
check("exe 直接给也算得出", desk_organizer.program_install_dir(os.path.join(expected, "桌面收纳盒.exe")) == expected)
check("不存在的路径返回空", desk_organizer.program_install_dir(r"C:\no_such_dir\x.lnk") == "")
check("空路径返回空", desk_organizer.program_install_dir("") == "")


class _FakeWindow:
    _pinned = True


class _FakeIcon:
    entry = {"名称": "桌面收纳盒", "文件": "桌面收纳盒.lnk", "原路径": ""}
    main_window = _FakeWindow()

    def abs_path(self):
        return main_shortcut


class _FakeEvent:
    def globalPos(self):
        from PyQt5.QtCore import QPoint
        return QPoint(0, 0)


# the menu gets bound methods, so the real methods are attached to the fake object and contextMenuEvent really runs
for _method_name in ("_open_item", "_open_folder", "_open_install_dir",
                     "_copy_path", "_show_properties", "_delete_to_trash"):
    setattr(_FakeIcon, _method_name, getattr(desk_organizer.BoxIcon, _method_name))


# 1) the slot method: Popen is replaced to see whether it opens the target folder
recorded = {}
real_popen = subprocess.Popen


def fake_popen(args, **kw):
    recorded["args"] = args
    return None


subprocess.Popen = fake_popen
try:
    desk_organizer.BoxIcon._open_install_dir(_FakeIcon())
finally:
    subprocess.Popen = real_popen

launch_args = recorded.get("args")
check("槽函数调用 explorer 打开安装目录",
     bool(launch_args) and launch_args[0] == "explorer" and os.path.normcase(launch_args[1]) == os.path.normcase(expected),
     repr(launch_args))

# 2) the menu: QMenu is replaced by a recorder and the real contextMenuEvent runs
captured = {}
real_qmenu = desk_organizer.QMenu


class _RecordingMenu:
    def __init__(self, *a, **k):
        self.menu_items = []

    def addAction(self, text, slot=None):
        self.menu_items.append(text)
        return None

    def addSeparator(self):
        self.menu_items.append(None)

    def exec_(self, pos=None):
        captured["items"] = list(self.menu_items)


desk_organizer.QMenu = _RecordingMenu
try:
    desk_organizer.BoxIcon.contextMenuEvent(_FakeIcon(), _FakeEvent())
finally:
    desk_organizer.QMenu = real_qmenu

menu_items = captured.get("items") or []
check("右键菜单里有这一项", install_dir_menu_text in menu_items, repr(menu_items))
if install_dir_menu_text in menu_items:
    position = menu_items.index(install_dir_menu_text)
    check("排在「打开所在位置」后面", position > 0 and menu_items[position - 1] == "📂 打开所在位置")

print("-" * 40)
print("全部通过" if failures == 0 else ("失败 %d 项" % failures))
sys.exit(0 if failures == 0 else 1)
