# -*- coding: utf-8 -*-
"""临时验收脚本：检查「打开程序所在安装目录」这个右键菜单项。
干什么：不启动整个窗口（不跟正在运行的实例抢托盘），只验
        1) 程序安装目录() 的解析结果
        2) 盒内图标._open_install_dir 真的去打开目标目录
        3) contextMenuEvent 里确实多出这一项，且排在「打开所在位置」后面
"""
import os
import sys
import subprocess

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, r"D:\zuomianshouna\源码")

import 收纳盒

桌面 = os.path.join(os.environ["USERPROFILE"], "Desktop")
主快捷方式 = os.path.join(桌面, "桌面收纳盒.lnk")
期望 = r"D:\zuomianshouna\发布\桌面收纳盒-v1.0.12-用户版"
菜单项 = "⚙ 打开程序所在安装目录"

失败 = 0


def 断言(名, 条件, 细节=""):
    global 失败
    if 条件:
        print("PASS " + 名 + (" " + 细节 if 细节 else ""))
    else:
        失败 += 1
        print("FAIL " + 名 + (" " + 细节 if 细节 else ""))


断言("lnk 解析出安装目录", 收纳盒.程序安装目录(主快捷方式) == 期望, 收纳盒.程序安装目录(主快捷方式))
断言("exe 直接给也算得出", 收纳盒.程序安装目录(os.path.join(期望, "桌面收纳盒.exe")) == 期望)
断言("不存在的路径返回空", 收纳盒.程序安装目录(r"C:\no_such_dir\x.lnk") == "")
断言("空路径返回空", 收纳盒.程序安装目录("") == "")


class _假主窗:
    _固定 = True


class _假图标:
    条目 = {"名称": "桌面收纳盒", "文件": "桌面收纳盒.lnk", "原路径": ""}
    主窗 = _假主窗()

    def 绝对路径(self):
        return 主快捷方式


class _假事件:
    def globalPos(self):
        from PyQt5.QtCore import QPoint
        return QPoint(0, 0)


# 菜单里传的是绑定方法，把真方法挂到假对象上，才能真跑一遍 contextMenuEvent
for _名 in ("_open_item", "_open_folder", "_open_install_dir",
            "_copy_path", "_show_properties", "_delete_to_trash"):
    setattr(_假图标, _名, getattr(收纳盒.盒内图标, _名))


# 1) 槽函数：换掉 Popen，看它是不是去开目标目录
记录 = {}
真_Popen = subprocess.Popen


def 假_Popen(args, **kw):
    记录["args"] = args
    return None


subprocess.Popen = 假_Popen
try:
    收纳盒.盒内图标._open_install_dir(_假图标())
finally:
    subprocess.Popen = 真_Popen

参数 = 记录.get("args")
断言("槽函数调用 explorer 打开安装目录",
     bool(参数) and 参数[0] == "explorer" and os.path.normcase(参数[1]) == os.path.normcase(期望),
     repr(参数))

# 2) 菜单：把 QMenu 换成记录器，跑一遍真正的 contextMenuEvent
捕获 = {}
真_QMenu = 收纳盒.QMenu


class _记录菜单:
    def __init__(self, *a, **k):
        self.项 = []

    def addAction(self, 文本, 槽=None):
        self.项.append(文本)
        return None

    def addSeparator(self):
        self.项.append(None)

    def exec_(self, pos=None):
        捕获["items"] = list(self.项)


收纳盒.QMenu = _记录菜单
try:
    收纳盒.盒内图标.contextMenuEvent(_假图标(), _假事件())
finally:
    收纳盒.QMenu = 真_QMenu

项 = 捕获.get("items") or []
断言("右键菜单里有这一项", 菜单项 in 项, repr(项))
if 菜单项 in 项:
    位置 = 项.index(菜单项)
    断言("排在「打开所在位置」后面", 位置 > 0 and 项[位置 - 1] == "📂 打开所在位置")

print("-" * 40)
print("全部通过" if 失败 == 0 else ("失败 %d 项" % 失败))
sys.exit(0 if 失败 == 0 else 1)
