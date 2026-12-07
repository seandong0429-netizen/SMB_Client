# -*- coding: utf-8 -*-
"""
跨平台开机自启管理模块。
零第三方依赖：
  - Windows: ctypes 调用 advapi32.dll 操作 HKCU\\...\\Run 注册表
  - macOS:   写入 LaunchAgent plist 到 ~/Library/LaunchAgents/
  - Linux:   写入 .desktop 到 ~/.config/autostart/

所有函数接收一个目标可执行文件的绝对路径（通常是 sys.executable）。
"""

import os
import sys
import platform
import ctypes
from ctypes import wintypes

# ========== 应用标识（注册表键名 / plist 文件名 / desktop 文件名） ==========
APP_ID = "YunKaiScanClient"

# ======================================================================
# Windows 实现
# ======================================================================

if platform.system() == "Windows":
    advapi32 = ctypes.WinDLL('advapi32.dll', use_last_error=True)

    HKEY_CURRENT_USER = wintypes.HKEY(0x80000001)
    KEY_READ = 0x20019
    KEY_WRITE = 0x20006
    REG_SZ = 1
    ERROR_FILE_NOT_FOUND = 2

    def _reg_open(key_handle, subkey_path, access):
        h = wintypes.HKEY()
        res = advapi32.RegOpenKeyExW(key_handle, subkey_path, 0, access, ctypes.byref(h))
        if res != 0:
            raise OSError(f"RegOpenKeyExW failed (error {res})")
        return h

    def _reg_close(h):
        advapi32.RegCloseKey(h)

    def _reg_query(h, value_name):
        # 先查询数据大小
        data_len = wintypes.DWORD(0)
        val_type = wintypes.DWORD(0)
        res = advapi32.RegQueryValueExW(
            h, value_name, None, ctypes.byref(val_type),
            None, ctypes.byref(data_len)
        )
        if res == ERROR_FILE_NOT_FOUND:
            return None
        if res != 0:
            raise OSError(f"RegQueryValueExW size failed (error {res})")
        if data_len.value == 0:
            return ""
        buf = ctypes.create_unicode_buffer(data_len.value // 2 + 1)
        res = advapi32.RegQueryValueExW(
            h, value_name, None, ctypes.byref(val_type),
            ctypes.cast(buf, ctypes.c_byte_p), ctypes.byref(data_len)
        )
        if res != 0:
            raise OSError(f"RegQueryValueExW data failed (error {res})")
        return buf.value

    def _reg_set(h, value_name, value_str):
        # REG_SZ 要求数据以 null (wchar_t '\0') 结尾，长度参数必须包含它
        data = ctypes.create_unicode_buffer(value_str)
        res = advapi32.RegSetValueExW(
            h, value_name, 0, REG_SZ,
            ctypes.cast(data, ctypes.c_byte_p),
            ctypes.sizeof(data)  # 包含末尾 '\x00\x00'
        )
        if res != 0:
            raise OSError(f"RegSetValueExW failed (error {res})")

    def _reg_delete(h, value_name):
        res = advapi32.RegDeleteValueW(h, value_name)
        # 返回值为 0 表示成功，ERROR_FILE_NOT_FOUND 表示键不存在（静默成功）
        if res not in (0, ERROR_FILE_NOT_FOUND):
            raise OSError(f"RegDeleteValueW failed (error {res})")

    def enable_autostart(exe_path):
        """把 exe_path 写入 HKCU\\Run 注册表，登录时自动启动。

        Windows Run 值通过 Shell 解析命令行：空格会分割参数。
        因此路径含空格时必须用双引号包裹，且只在必要时添加（避免影响无空格路径）。
        """
        # 只在路径含空格且尚未带引号时才加引号
        if ' ' in exe_path and not (exe_path.startswith('"') and exe_path.endswith('"')):
            value = f'"{exe_path}"'
        else:
            value = exe_path
        h = _reg_open(HKEY_CURRENT_USER, _RUN_REG_PATH, KEY_WRITE)
        try:
            _reg_set(h, APP_ID, value)
        finally:
            _reg_close(h)

    def disable_autostart():
        """从注册表删除自启项。"""
        h = _reg_open(HKEY_CURRENT_USER, _RUN_REG_PATH, KEY_WRITE)
        try:
            _reg_delete(h, APP_ID)
        finally:
            _reg_close(h)

    def is_autostart_enabled():
        """读取注册表，返回 (enabled, current_path)。"""
        try:
            h = _reg_open(HKEY_CURRENT_USER, _RUN_REG_PATH, KEY_READ)
        except OSError:
            return False, None
        try:
            val = _reg_query(h, APP_ID)
            if val is None:
                return False, None
            return True, val
        finally:
            _reg_close(h)

    def repair_autostart_path(exe_path):
        """
        应用启动时调用：如果注册表中的路径和当前 exe 不一致，
        自动修正（应对升级/改名后路径变化的情况）。
        同时修复：旧版本写入的"不含引号的空格路径"——注册表值应该和
        apply_quotes(exe_path) 一致，而不是仅路径去引号后相同。
        返回 True 表示修正了路径，False 表示不需要修正。
        """
        enabled, current = is_autostart_enabled()
        if enabled:
            # 注册表值应该等于 apply_quotes(exe_path) —— 这样无论旧版
            # 是多写了引号、少写了引号、还是路径不同，都能一次性修正。
            expected = apply_quotes(exe_path)
            if current != expected:
                enable_autostart(exe_path)
                return True
        return False

    # Windows 注册表路径
    _RUN_REG_PATH = r"Software\Microsoft\Windows\CurrentVersion\Run"


# ======================================================================
# macOS 实现
# ======================================================================

elif platform.system() == "Darwin":
    _LA_DIR = os.path.expanduser("~/Library/LaunchAgents")
    _LA_PLIST = os.path.join(_LA_DIR, f"com.{APP_ID.lower()}.plist")

    def _build_plist(exe_path):
        return f"""<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN"
  "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>Label</key>
    <string>com.{APP_ID.lower()}</string>
    <key>ProgramArguments</key>
    <array>
        <string>{exe_path}</string>
    </array>
    <key>RunAtLoad</key>
    <true/>
</dict>
</plist>
"""

    def enable_autostart(exe_path):
        os.makedirs(_LA_DIR, exist_ok=True)
        with open(_LA_PLIST, 'w', encoding='utf-8') as f:
            f.write(_build_plist(exe_path))

    def disable_autostart():
        try:
            os.remove(_LA_PLIST)
        except FileNotFoundError:
            pass

    def is_autostart_enabled():
        if not os.path.exists(_LA_PLIST):
            return False, None
        try:
            import plistlib
            with open(_LA_PLIST, 'rb') as f:
                plist = plistlib.load(f)
            args = plist.get("ProgramArguments", [])
            if args:
                return True, args[0]
            return True, None
        except OSError:
            return False, None

    def repair_autostart_path(exe_path):
        enabled, current = is_autostart_enabled()
        if enabled and current != exe_path:
            enable_autostart(exe_path)
            return True
        return False


# ======================================================================
# Linux 实现
# ======================================================================

else:
    _LINUX_DIR = os.path.expanduser("~/.config/autostart")
    _LINUX_DESKTOP = os.path.join(_LINUX_DIR, f"{APP_ID}.desktop")

    def _build_desktop(exe_path):
        return f"""[Desktop Entry]
Type=Application
Name=YunKai Scan Client
Exec={exe_path}
X-GNOME-Autostart-enabled=true
"""

    def enable_autostart(exe_path):
        os.makedirs(_LINUX_DIR, exist_ok=True)
        with open(_LINUX_DESKTOP, 'w', encoding='utf-8') as f:
            f.write(_build_desktop(exe_path))

    def disable_autostart():
        try:
            os.remove(_LINUX_DESKTOP)
        except FileNotFoundError:
            pass

    def is_autostart_enabled():
        if not os.path.exists(_LINUX_DESKTOP):
            return False, None
        try:
            with open(_LINUX_DESKTOP, 'r', encoding='utf-8') as f:
                content = f.read()
            import re
            m = re.search(r'^Exec=(.+)$', content, re.MULTILINE)
            return True, m.group(1).strip() if m else None
        except OSError:
            return False, None

    def repair_autostart_path(exe_path):
        enabled, current = is_autostart_enabled()
        if enabled and current != exe_path:
            enable_autostart(exe_path)
            return True
        return False
