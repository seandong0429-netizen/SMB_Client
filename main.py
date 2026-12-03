# Author: Sean
# Email: fishis@126.com

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
import threading
from smb.SMBConnection import SMBConnection
from nmb.NetBIOS import NetBIOS
import socket
import os
import posixpath
import platform
import tempfile
import subprocess
import datetime

import sys

import json
from PIL import Image
import pystray
import autostart

 # Branding Configuration
APP_TITLE = "云铠办公扫描客户端"
APP_VERSION = "1.4"
APP_ICON_NAME = "keheng.ico"
COMPANY_NAME = "科恒办公"

class SMBBrowserApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_TITLE} {APP_VERSION}")
        self.root.geometry("800x600")
       
        # Style
        self.style = ttk.Style()
        self.style.theme_use('clam')
       
        self.conn = None
        self._connected_server = None
        self.current_share = None
        self.current_path = ""
        self.file_list = []
        self._directory_request_id = 0
       
        # Selection states
        self.CHECKED = "☑"
        self.UNCHECKED = "☐"
        self._is_all_selected = False
        self._ui_busy = False  # True during batch ops to avoid interrupting user
       
        # Config path in user home directory
        self.config_dir = os.path.join(os.path.expanduser("~"), ".yunkai_smb_client")
        if not os.path.exists(self.config_dir):
            os.makedirs(self.config_dir)
        self.config_file = os.path.join(self.config_dir, "config.json")
       
        # For thread safety in UI updates
        self.lock = threading.RLock()
       
        # Heartbeat for keeping SMB connection alive
        self._heartbeat_interval = 30000  # 30 seconds
        self._heartbeat_job = None
        self._heartbeat_paused = False
        self._window_hidden = False  # 窗口是否隐藏到托盘（心跳+自动下载继续运行，仅跳过UI刷新）

        # 自动下载任务状态（独立于手动操作的 _ui_busy）
        self.auto_download_enabled = False
        self.auto_download_server = None
        self.auto_download_share = None
        self.auto_download_path = ""
        self.auto_download_target_dir = ""
        self._auto_download_running = False
        self._auto_download_generation = 0
        self._auto_file_observations = {}
        self._auto_pending_delete = {}
        self._active_remote_files = set()
        self._task_state_lock = threading.Lock()
        
        # Default download path (Desktop)
        self.download_save_path = tk.StringVar(value=os.path.join(os.path.expanduser("~"), "Desktop"))

        # 开机自启开关（运行时状态，load_config 会覆盖）
        self.auto_startup_enabled = False
        
        # Path Memory Variables
        self.last_share = None
        self.last_path = ""
        self.favorites = {} # Format: { "Display Name": {"share": "share", "path": "path"} }

        self.setup_ui()
        self.setup_menu()
        self.load_config()
        
        # System Tray Protocol
        self.root.protocol('WM_DELETE_WINDOW', self.on_closing)

        # Auto-connect if server IP is remembered.
        # Note: password can be empty for guest/anonymous access (common for copiers),
        # and connect() already handles fallback auth profiles for that case.
        if self.server_ip.get().strip():
            self.root.after(100, lambda: self.start_connect_thread(is_auto=True))
            
        # Refresh Favorites UI after loading config
        self.refresh_favorites_ui()
        self._update_auto_download_button()

        # 开机自启：同步 UI 状态 + 自修复路径
        self.auto_startup_var.set(self.auto_startup_enabled)
        try:
            if autostart.repair_autostart_path(sys.executable):
                # 路径被修正了，可能是改名/升级导致的
                print("Autostart path repaired")
        except Exception as e:
            print(f"Autostart repair failed: {e}")

    def resource_path(self, relative_path):
        """ Get absolute path to resource, works for dev and for PyInstaller """
        try:
            # PyInstaller creates a temp folder and stores path in _MEIPASS
            base_path = sys._MEIPASS
        except Exception:
            base_path = os.path.abspath(".")
        return os.path.join(base_path, relative_path)

    def setup_menu(self):
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)
        
        help_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="帮助", menu=help_menu)
        help_menu.add_command(label="关于", command=self.show_about)

    def show_about(self):
        # Create a custom TopLevel window
        about_window = tk.Toplevel(self.root)
        about_window.title("关于")
        about_window.geometry("320x480")
        about_window.resizable(False, False)
        about_window.configure(bg='white')  # White background
        
        # Center the window
        self.root.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() // 2) - 160
        y = self.root.winfo_y() + (self.root.winfo_height() // 2) - 240
        about_window.geometry(f"+{x}+{y}")

        # Main container with white background
        container = tk.Frame(about_window, bg='white', padx=20, pady=20)
        container.pack(fill=tk.BOTH, expand=True)

        # Title
        tk.Label(container, text=APP_TITLE, font=("Helvetica", 18, "bold"), bg='white', fg='#333333').pack(pady=(10, 5))
        tk.Label(container, text=f"v{APP_VERSION}", font=("Helvetica", 12), bg='white', fg='#888888').pack(pady=(0, 20))
        
        # Info card
        info_frame = tk.Frame(container, bg='#f5f5f5', padx=15, pady=10) # Light gray bg for info
        info_frame.pack(fill=tk.X, pady=(0, 20))
        
        tk.Label(info_frame, text="作者：Sean", font=("Helvetica", 11), bg='#f5f5f5', fg='#333333').pack(anchor='w')
        tk.Label(info_frame, text="邮箱：fishis@126.com", font=("Helvetica", 11), bg='#f5f5f5', fg='#333333').pack(anchor='w')
        
        # QR Code Image Section
        try:
            # Use resource_path helper for PyInstaller compatibility
            img_path = self.resource_path("wechat_qr.png")
            
            if os.path.exists(img_path):
                # Load image
                original_image = tk.PhotoImage(file=img_path)
                
                # Auto-resize logic (simple subsample)
                w = original_image.width()
                h = original_image.height()
                
                # Target width ~200px
                target_w = 200
                if w > target_w:
                    factor = int(w / target_w)
                    if factor < 1: factor = 1
                    about_window.image = original_image.subsample(factor, factor)
                else:
                    about_window.image = original_image
                
                img_label = tk.Label(container, image=about_window.image, bg='white')
                img_label.pack(pady=5)
                
                tk.Label(container, text="扫一扫添加微信", font=("Helvetica", 10), bg='white', fg='#666666').pack(pady=(5, 0))
            else:
                 tk.Label(container, text="(未找到名片图片)", bg='white', fg='#999').pack(pady=20)
                
        except Exception as e:
            print(f"Error loading image: {e}")
            tk.Label(container, text="(图片加载失败: 格式不支持?)", bg='white', fg='red').pack(pady=20)
            
        # Close button styled
        tk.Button(container, text="关闭", command=about_window.destroy, 
                  highlightbackground='white').pack(side=tk.BOTTOM, pady=(10, 0))

    def setup_ui(self):
        # Top Frame: Connection Settings
        top_frame = ttk.Frame(self.root, padding="10")
        top_frame.pack(fill=tk.X)
        
        # Grid layout for top frame
        ttk.Label(top_frame, text="复印机地址:").grid(row=0, column=0, padx=5, sticky=tk.W)
        self.server_ip = tk.StringVar()
        ttk.Entry(top_frame, textvariable=self.server_ip, width=15).grid(row=0, column=1, padx=5)
        
        self.port = tk.StringVar(value="445")

        ttk.Label(top_frame, text="用户:").grid(row=0, column=2, padx=5, sticky=tk.W)
        self.username = tk.StringVar(value="guest")
        ttk.Entry(top_frame, textvariable=self.username, width=12).grid(row=0, column=3, padx=5)
        
        ttk.Label(top_frame, text="密码:").grid(row=0, column=4, padx=5, sticky=tk.W)
        self.password = tk.StringVar()
        ttk.Entry(top_frame, textvariable=self.password, show="*", width=12).grid(row=0, column=5, padx=5)
        
        self.connect_btn = ttk.Button(top_frame, text="连接", command=self.start_connect_thread)
        self.connect_btn.grid(row=0, column=6, padx=10)

        # Middle Frame: File Browser
        mid_frame = ttk.Frame(self.root, padding="10")
        mid_frame.pack(fill=tk.BOTH, expand=True)

        # Toolbar
        toolbar = ttk.Frame(mid_frame)
        toolbar.pack(fill=tk.X, pady=(0, 5))
        
        self.back_btn = ttk.Button(toolbar, text="返回", state=tk.DISABLED, command=self.go_back)
        self.back_btn.pack(side=tk.LEFT)
        
        self.refresh_btn = ttk.Button(toolbar, text="刷新", state=tk.DISABLED, command=self.on_refresh)
        self.refresh_btn.pack(side=tk.LEFT, padx=5)
        
        self.path_label = ttk.Label(toolbar, text="未连接", anchor="w")
        self.path_label.pack(side=tk.LEFT, padx=10, fill=tk.X, expand=True)
        
        self.fav_btn = ttk.Button(toolbar, text="⭐ 收藏当前", state=tk.DISABLED, command=self.add_favorite)
        self.fav_btn.pack(side=tk.RIGHT, padx=5)

        self.auto_download_btn = ttk.Button(toolbar, text="开启自动下载", state=tk.DISABLED, command=self.toggle_auto_download)
        self.auto_download_btn.pack(side=tk.RIGHT, padx=5)

        # 开机自启勾选框
        self.auto_startup_var = tk.BooleanVar(value=False)
        self.auto_startup_cb = ttk.Checkbutton(
            toolbar, text="开机自启", variable=self.auto_startup_var,
            command=self.toggle_auto_startup
        )
        self.auto_startup_cb.pack(side=tk.RIGHT, padx=5)

        # Favorites Frame (Target 2)
        self.fav_frame = ttk.Frame(mid_frame)
        self.fav_frame.pack(fill=tk.X, pady=(0, 5))

        # Download Path Selection Frame
        dl_frame = ttk.Frame(mid_frame)
        dl_frame.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(dl_frame, text="下载保存位置:").pack(side=tk.LEFT, padx=(0, 5))
        self.dl_path_entry = ttk.Entry(dl_frame, textvariable=self.download_save_path)
        self.dl_path_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        ttk.Button(dl_frame, text="选择...", command=self.choose_dl_path, width=8).pack(side=tk.LEFT)

        # Treeview for files
        columns = ("Name", "Size", "Time", "Type")
        
        # Container for tree and scrollbar
        tree_frame = ttk.Frame(mid_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)
        
        # Scrollbar first (packed right)
        scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.tree = ttk.Treeview(tree_frame, columns=columns, show="headings", yscrollcommand=scrollbar.set)
        
        self.tree.heading("Name", text="名称", anchor="center")
        self.tree.heading("Size", text="大小")
        self.tree.heading("Time", text="时间")
        self.tree.heading("Type", text="类型")
        
        self.tree.column("Name", width=350, anchor="w")
        self.tree.column("Size", width=100)
        self.tree.column("Time", width=150)
        self.tree.column("Type", width=100)
        
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        scrollbar.config(command=self.tree.yview)
        
        self.tree.bind("<Double-1>", self.on_double_click)
        self.tree.bind("<ButtonRelease-1>", self.on_tree_click)

        # Bottom Frame: Actions
        bottom_frame = ttk.Frame(self.root, padding="10")
        bottom_frame.pack(fill=tk.X)
        
        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(bottom_frame, textvariable=self.status_var).pack(side=tk.LEFT)
        
        # Actions Selection
        action_frame = ttk.Frame(bottom_frame)
        action_frame.pack(side=tk.RIGHT)

        self.btn_select_all = ttk.Button(action_frame, text=f"{self.UNCHECKED} 全选", command=self.on_select_all, state=tk.DISABLED)
        self.btn_select_all.pack(side=tk.LEFT, padx=10)

        self.btn_delete = ttk.Button(action_frame, text="仅删除", state=tk.DISABLED, command=lambda: self.execute_action("仅删除"))
        self.btn_delete.pack(side=tk.LEFT, padx=5)
        
        self.btn_download = ttk.Button(action_frame, text="仅下载", state=tk.DISABLED, command=lambda: self.execute_action("仅下载"))
        self.btn_download.pack(side=tk.LEFT, padx=5)

        self.btn_down_del = ttk.Button(action_frame, text="下载并删除", state=tk.DISABLED, command=lambda: self.execute_action("下载并删除"))
        self.btn_down_del.pack(side=tk.LEFT, padx=5)

    def choose_dl_path(self):
        path = filedialog.askdirectory(initialdir=self.download_save_path.get())
        if path:
            self.download_save_path.set(path)

    def load_config(self):
        try:
            if os.path.exists(self.config_file):
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    config = json.load(f)
                    self.server_ip.set(config.get("ip", ""))
                    self.port.set(config.get("port", "445"))
                    self.username.set(config.get("user", "guest"))
                    self.password.set(config.get("password", ""))
                    # Load saved download path if exists, else Default is already set in __init__
                    saved_path = config.get("download_path", "")
                    if saved_path and os.path.exists(saved_path):
                        self.download_save_path.set(saved_path)
                    
                    # Target 1: Load last path memory
                    self.last_share = config.get("last_share")
                    self.last_path = config.get("last_path", "")
                    
                    # Target 2: Load favorites
                    self.favorites = config.get("favorites", {})

                    # 自动下载配置与“已下载但待删除”的恢复状态
                    self.auto_download_enabled = bool(config.get("auto_download_enabled", False))
                    self.auto_download_server = config.get("auto_download_server")
                    self.auto_download_share = config.get("auto_download_share")
                    self.auto_download_path = config.get("auto_download_path", "")
                    self.auto_download_target_dir = (
                        config.get("auto_download_target_dir", "") or self.download_save_path.get()
                    )
                    pending_delete = config.get("auto_pending_delete", {})
                    if isinstance(pending_delete, dict):
                        self._auto_pending_delete = pending_delete
                    # 旧配置未绑定服务器时必须重新确认，避免恢复到错误的连接上
                    if self.auto_download_enabled and (
                            not self.auto_download_share or not self.auto_download_server):
                        self.auto_download_enabled = False

                    # 开机自启设置
                    self.auto_startup_enabled = bool(config.get("auto_startup_enabled", False))
        except Exception as e:
            print(f"Failed to load config: {e}")

    def save_config(self):
        try:
            with self._task_state_lock:
                auto_pending_delete = dict(self._auto_pending_delete)
            config = {
                "ip": self.server_ip.get(),
                "port": self.port.get(),
                "user": self.username.get(),
                "password": self.password.get(),
                "download_path": self.download_save_path.get(),
                # 记忆最后一次成功访问的路径，而非当前会话视图（根目录不覆盖记忆）
                "last_share": self.last_share,
                "last_path": self.last_path,
                "favorites": self.favorites,
                "auto_download_enabled": self.auto_download_enabled,
                "auto_download_server": self.auto_download_server,
                "auto_download_share": self.auto_download_share,
                "auto_download_path": self.auto_download_path,
                "auto_download_target_dir": self.auto_download_target_dir,
                "auto_pending_delete": auto_pending_delete,
                "auto_startup_enabled": self.auto_startup_enabled
            }
            # 先写临时文件再原子替换，避免写入中断导致配置损坏
            tmp_file = self.config_file + ".tmp"
            with open(tmp_file, 'w', encoding='utf-8') as f:
                json.dump(config, f, ensure_ascii=False)
            os.replace(tmp_file, self.config_file)
        except Exception as e:
            print(f"Failed to save config: {e}")

    def update_status(self, msg):
        self.root.after(0, lambda: self.status_var.set(msg))

    def show_error(self, title, msg):
        self.root.after(0, lambda: messagebox.showerror(title, msg))

    def start_connect_thread(self, is_auto=False):
        # 连接前先停止心跳，避免与连接过程并发访问连接对象
        self.stop_heartbeat()
        self.connect_btn.config(state=tk.DISABLED)
        self.update_status("正在连接...")
        threading.Thread(target=self._connect_and_restore, kwargs={'is_auto': is_auto}, daemon=True).start()

    def _connect_and_restore(self, is_auto=False):
        """执行连接，并确保无论成功失败都恢复连接按钮状态。"""
        try:
            self.connect(is_auto=is_auto)
        finally:
            self.root.after(0, lambda: self.connect_btn.config(state=tk.NORMAL))

    def close_connection(self):
        """关闭当前 SMB 连接（可重复调用）。"""
        with self.lock:
            if self.conn is not None:
                try:
                    self.conn.close()
                except Exception:
                    pass
                self.conn = None
            self._connected_server = None

    def connect(self, is_auto=False):
        # 重连前先释放旧连接，避免 socket 泄漏
        self.close_connection()

        addr_input = self.server_ip.get().strip()
        user_port_str = self.port.get().strip()
        user = self.username.get().strip()
        password = self.password.get().strip()
        
        if not addr_input:
            self.show_error("错误", "请输入复印机地址")
            self.update_status("就绪")
            return

        if (self.auto_download_enabled
                and self._normalize_server(self.auto_download_server) != self._normalize_server(addr_input)):
            self._stop_auto_download("服务器地址已切换，自动下载已停止；如需继续，请重新开启并确认。")

        # Resolve hostname to IP if needed
        real_ip = addr_input
        try:
            # Check if it's already an IP
            socket.inet_aton(addr_input)
        except socket.error:
            # Not an IP, try to resolve
            try:
                self.update_status(f"正在解析主机名 {addr_input}...")
                real_ip = socket.gethostbyname(addr_input)
                self.update_status(f"主机名已解析: {addr_input} -> {real_ip}")
            except Exception as e:
                 print(f"DNS Resolution failed: {e}")
                 # Continue anyway, pysmb/socket might handle it or fail later
                 pass

        ports_to_try = []
        if user_port_str:
            try:
                p = int(user_port_str)
            except ValueError:
                self.show_error("错误", f"端口号必须是整数: {user_port_str}")
                self.update_status("就绪")
                return
            if not (1 <= p <= 65535):
                self.show_error("错误", f"端口号超出范围(1-65535): {p}")
                self.update_status("就绪")
                return
            ports_to_try.append(p)
            # If user left it as default 445, also try 139 as fallback
            if p == 445:
                ports_to_try.append(139)
        else:
            ports_to_try = [445, 139]

        client_name = socket.gethostname()
        
        # Try to resolve NetBIOS name once
        # Prepare list of remote names to try
        remote_names = []
        try:
            # Use the resolved IP for NetBIOS query
            self.update_status(f"正在解析 NetBIOS 名称 {real_ip}...")
            nb = NetBIOS()
            resolved = nb.queryIPForName(real_ip, port=137, timeout=2)
            nb.close()
            if resolved:
                remote_names.append(resolved[0])
        except Exception as e:
            print(f"NetBIOS resolution failed: {e}")
        
        # Always add fallback *SMBSERVER if not already present
        if "*SMBSERVER" not in remote_names:
            remote_names.append("*SMBSERVER")

        # Ensure client_name is valid for NetBIOS (max 15 chars)
        if not client_name:
            client_name = "SMBClient"
        # Take first part of FQDN and truncate
        client_name = client_name.split('.')[0]
        if len(client_name) > 15:
            client_name = client_name[:15]
            
        success = False
        errors = {}

        # Prepare list of connection profiles to try (username, use_ntlm_v2, sign_options, description)
        profiles_to_try = [
            (user, True, 2, "默认(NTLMv2)"),
        ]
        
        # If the user is default guest and no password, try other combinations for legacy copiers
        if user.lower() == "guest" and not password:
            profiles_to_try.extend([
                ("", True, 2, "匿名(空用户名)"),
                ("guest", False, 2, "guest+NTLMv1"),
                ("", False, 2, "匿名+NTLMv1"),
            ])
        else:
            profiles_to_try.append((user, False, 2, "指定用户+NTLMv1(降级)"))

        for port in ports_to_try:
            port_success = False
            for r_name in remote_names:
                for p_user, p_ntlmv2, p_sign, p_desc in profiles_to_try:
                    try:
                        self.update_status(f"正在尝试 {real_ip}:{port} [{r_name}] - {p_desc}...")
                        
                        is_direct = (port == 445)
                        # 先 connect 成功再赋值 self.conn，
                        # 避免心跳线程拿到半初始化（未 connect）的 conn
                        new_conn = SMBConnection(
                            p_user,
                            password,
                            client_name,
                            r_name,
                            use_ntlm_v2=p_ntlmv2,
                            sign_options=p_sign,
                            is_direct_tcp=is_direct
                        )

                        if new_conn.connect(real_ip, port, timeout=5):
                            with self.lock:
                                self.conn = new_conn
                            success = True
                            port_success = True
                            self.update_status(f"已连接到 {real_ip} 端口 {port}")

                            # Update the UI port to show what actually worked
                            self.root.after(0, lambda p=port: self.port.set(str(p)))
                            break # Break profiles loop
                        else:
                            errors[f"{port}-{r_name}-{p_desc}"] = "认证失败"
                            try:
                                new_conn.close()
                            except Exception:
                                pass
                            self.close_connection()
                    except Exception as e:
                        err_str = str(e)
                        errors[f"{port}-{r_name}-{p_desc}"] = err_str
                        print(f"Failed on port {port} name {r_name} profile {p_desc}: {e}")
                        self.close_connection()
                        
                        # Network level errors mean we shouldn't retry authentication combos
                        err_lower = err_str.lower()
                        if "time" in err_lower or "socket" in err_lower or "refused" in err_lower or "unreachable" in err_lower:
                            break # Break profiles loop, try next remote name or port
                
                if port_success:
                    break # Break remote_names loop
            
            if port_success:
                break # Break ports loop
        
        if success:
            self._connected_server = addr_input
            # Save successful connection details
            self.save_config()
            try:
                with self.lock:
                    protocol_ver = "SMB2/3" if self.conn.isUsingSMB2 else "SMB1"
                self.update_status(f"已连接到 {real_ip} (协议: {protocol_ver})")
                
                if self.last_share:
                    self.update_status(f"正在自动进入上次路径: {self.last_share}...")
                    self.current_share = self.last_share
                    self.current_path = self.last_path or ""
                    threading.Thread(target=self.list_files, kwargs={'is_auto_jump': True}, daemon=True).start()
                else:
                    self.update_status("正在列出共享...")
                    with self.lock:
                        shares = self.conn.listShares()
                    self.root.after(0, lambda: self.show_shares(shares))
            except Exception as e:
                self.show_error("列出共享错误", str(e))
                self.update_status("已连接 (获取列表失败)")
        else:
            error_details = "\n".join([f"端口 {p}: {e}" for p, e in errors.items()])
            if is_auto:
                # 友好提示：自动连接失败，引导用户手动处理
                friendly_msg = (
                    f"自动连接到 {real_ip} 失败。\n\n"
                    f"请检查：\n"
                    f"• 复印机是否已开机并连入网络\n"
                    f"• 输入的地址是否正确\n"
                    f"• 网络是否可达\n\n"
                    f"确认无误后，请点击“连接”按钮手动重试。"
                )
                self.show_error("自动连接失败", friendly_msg)
            else:
                self.show_error("连接错误", f"无法连接到 {real_ip}.\n\n错误详情:\n{error_details}")
            self.update_status("连接失败")
            self.close_connection()
        
        if success:
             self.root.after(0, lambda: self.fav_btn.config(state=tk.NORMAL))
             self.root.after(0, self._update_auto_download_button)
             self.schedule_heartbeat()
             self._maybe_start_auto_download()

    def show_shares(self, shares):
        # 批量操作期间不得重置按钮和清空树，避免打断用户操作
        if self._ui_busy:
            return
        # 仅重置当前会话视图，不覆盖 last_share/last_path 记忆
        self.current_share = None
        self.current_path = ""
        
        self.path_label.config(text=f"\\\\{self.server_ip.get()}")
        self.back_btn.config(state=tk.DISABLED)
        self.refresh_btn.config(state=tk.NORMAL)
        self.btn_delete.config(state=tk.DISABLED)
        self.btn_download.config(state=tk.DISABLED)
        self.btn_down_del.config(state=tk.DISABLED)
        self.btn_select_all.config(state=tk.DISABLED, text=f"{self.UNCHECKED} 全选")
        self._is_all_selected = False
        self.fav_btn.config(state=tk.NORMAL) # Still connected, still can favorite (though maybe less useful at root)
        
        # Clear tree
        for item in self.tree.get_children():
            self.tree.delete(item)
            
        for share in shares:
            # Filter special shares, those containing '$', and 'Distribute'
            if share.isSpecial:
                continue
            if '$' in share.name:
                continue
            if share.name.lower() == 'distribute':
                continue
                
            self.tree.insert("", "end", values=(f"{self.UNCHECKED} {share.name}", "共享文件夹", "", "文件夹"), iid=share.name)

    def schedule_heartbeat(self):
        """在未暂停且已连接时安排下一次心跳。"""
        self.stop_heartbeat()
        if self._heartbeat_paused or self.conn is None:
            return
        self._heartbeat_job = self.root.after(self._heartbeat_interval, self._heartbeat_tick)

    def stop_heartbeat(self):
        """Cancel the heartbeat timer."""
        if self._heartbeat_job:
            self.root.after_cancel(self._heartbeat_job)
            self._heartbeat_job = None

    def pause_heartbeat(self):
        """暂停心跳，并取消已经安排的定时器。"""
        self._heartbeat_paused = True
        self.stop_heartbeat()

    def resume_heartbeat(self):
        """恢复心跳；未连接时等待连接成功后启动。"""
        self._heartbeat_paused = False
        self.schedule_heartbeat()

    def _heartbeat_tick(self):
        """Perform a lightweight connection check and reschedule."""
        self._heartbeat_job = None
        if self.conn is None:
            return
        threading.Thread(target=self._heartbeat_check, daemon=True).start()

    def _heartbeat_check(self):
        """Verify connection health and optionally refresh file list incrementally."""
        try:
            with self.lock:
                if self.current_share:
                    files = self.conn.listPath(self.current_share, self.current_path)
                else:
                    self.conn.listShares()
                    files = None
            # Smart refresh: update UI incrementally if user is not busy and window is visible
            if files is not None and not self._ui_busy and not self._window_hidden:
                self.root.after(0, lambda: self._smart_refresh(files))
            self._maybe_start_auto_download()
            self.root.after(0, self.schedule_heartbeat)
        except Exception as e:
            print(f"Heartbeat connection check failed: {e}")
            self.update_status("连接已断开，正在自动重连...")
            self.root.after(0, lambda: self.start_connect_thread(is_auto=True))

    def _smart_refresh(self, new_files):
        """Incrementally update the file tree while preserving user selections."""
        # Snapshot current selections before mutation
        saved_selections = {}
        for item_id in self.tree.get_children():
            val = str(self.tree.item(item_id, 'values')[0])
            filename = val.split(" ", 1)[1] if " " in val else val
            saved_selections[filename] = val.startswith(self.CHECKED)

        # Build lookup of new files
        new_map = {}
        for f in new_files:
            if f.filename in ['.', '..']:
                continue
            new_map[f.filename] = f

        existing_ids = set(self.tree.get_children())
        new_names = set(new_map.keys())

        # 1. Remove deleted files
        removed = existing_ids - new_names
        for name in removed:
            self.tree.delete(name)

        # 2. Update or add files
        for name, f in new_map.items():
            ftype = "文件夹" if f.isDirectory else "文件"
            size = f"{f.file_size / 1024:.1f} KB" if not f.isDirectory else ""
            time_str = ""
            try:
                if hasattr(f, 'last_write_time') and f.last_write_time:
                    time_str = datetime.datetime.fromtimestamp(f.last_write_time).strftime('%Y-%m-%d %H:%M:%S')
            except Exception:
                pass

            if name in existing_ids:
                # Update existing item but preserve checkbox state
                was_checked = saved_selections.get(name, False)
                prefix = self.CHECKED if was_checked else self.UNCHECKED
                new_values = (f"{prefix} {name}", size, time_str, ftype)
                self.tree.item(name, values=new_values)
            else:
                # Add new item (not checked)
                self.tree.insert("", "end", iid=name,
                                 values=(f"{self.UNCHECKED} {name}", size, time_str, ftype))

        self._is_all_selected = all(
            str(self.tree.item(i, 'values')[0]).startswith(self.CHECKED)
            for i in self.tree.get_children()
        ) if self.tree.get_children() else False

        # Show subtle indicator if anything changed
        if removed or (new_names - existing_ids):
            added = len(new_names - existing_ids)
            removed_count = len(removed)
            msg_parts = []
            if added:
                msg_parts.append(f"新增 {added}")
            if removed_count:
                msg_parts.append(f"删除 {removed_count}")
            if msg_parts:
                self.update_status(f"目录已更新（{'，'.join(msg_parts)}）")
        
    def on_double_click(self, event):
        item_id = self.tree.focus()
        if not item_id:
            return
        item = self.tree.item(item_id)
        name_val = str(item['values'][0])
        name = name_val.split(" ", 1)[1] if " " in name_val else name_val
        i_type = item['values'][3] # Type is at index 3 (Name, Size, Time, Type)
        
        if i_type == "文件夹" or self.current_share is None:
            self.enter_directory(name)
        else:
            self.open_file(name)

    def on_tree_click(self, event):
        # Only handle checkbox clicks if we have an active share
        if self.current_share is None:
            return

        region = self.tree.identify("region", event.x, event.y)
        if region == "cell":
            column = self.tree.identify_column(event.x)
            if column == '#1':  # "Select" Column
                item_id = self.tree.focus()
                if item_id:
                    item = self.tree.item(item_id)
                    current_val = item['values'][0]
                    # Toggle selection symbol inside the string
                    current_str = str(current_val)
                    if current_str.startswith(self.UNCHECKED):
                        new_val = current_str.replace(self.UNCHECKED, self.CHECKED, 1)
                    else:
                        new_val = current_str.replace(self.CHECKED, self.UNCHECKED, 1)
                        
                    # Update the "Name" column (index 0) for this item
                    new_values = list(item['values'])
                    new_values[0] = new_val
                    
                    self.tree.item(item_id, values=new_values)
                    
                    self.update_select_all_state()

    def update_select_all_state(self):
        # Check if all items are checked
        all_checked = True
        has_items = False
        for item_id in self.tree.get_children():
            has_items = True
            item = self.tree.item(item_id)
            if self.UNCHECKED in str(item['values'][0]):
                all_checked = False
                break
        
        if has_items and all_checked:
            if not self._is_all_selected:
                self._is_all_selected = True
                self.btn_select_all.config(text=f"{self.CHECKED} 全选")
        else:
            if self._is_all_selected:
                self._is_all_selected = False
                self.btn_select_all.config(text=f"{self.UNCHECKED} 全选")

    def on_select_all(self):
        # Toggle select all state
        if self.current_share is None:
            return
            
        self._is_all_selected = not self._is_all_selected
        target_state = self.CHECKED if self._is_all_selected else self.UNCHECKED
        self.btn_select_all.config(text=f"{target_state} 全选")
        for item_id in self.tree.get_children():
            item = self.tree.item(item_id)
            current_str = str(item['values'][0])
            
            needs_update = False
            new_val = current_str
            if target_state == self.CHECKED and current_str.startswith(self.UNCHECKED):
                new_val = current_str.replace(self.UNCHECKED, self.CHECKED, 1)
                needs_update = True
            elif target_state == self.UNCHECKED and current_str.startswith(self.CHECKED):
                new_val = current_str.replace(self.CHECKED, self.UNCHECKED, 1)
                needs_update = True
                
            if needs_update:
                new_values = list(item['values'])
                new_values[0] = new_val
                
                self.tree.item(item_id, values=new_values)

    def open_file(self, filename):
        threading.Thread(target=self.perform_file_open, args=(filename,), daemon=True).start()

    def _open_local_file(self, path):
        """跨平台调用系统默认程序打开本地文件。"""
        system = platform.system()
        if system == "Windows":
            os.startfile(path)
        elif system == "Darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])

    def perform_file_open(self, filename):
        share = self.current_share
        try:
            self.update_status(f"正在准备预览 {filename}...")
            
            path_to_file = filename
            if self.current_path:
                path_to_file = f"{self.current_path}/{filename}"
            
            # 使用临时目录的子目录作为缓存
            temp_dir = tempfile.gettempdir()
            cache_dir = os.path.join(temp_dir, "smb_browser_cache")
            if not os.path.exists(cache_dir):
                os.makedirs(cache_dir, exist_ok=True)
            
            save_path = os.path.join(cache_dir, filename)
            
            # 下载文件
            with open(save_path, 'wb') as f:
                with self.lock:
                    self.conn.retrieveFile(share, path_to_file, f)
            
            self.update_status(f"正在打开 {filename}...")
            
            # 跨平台打开文件
            self._open_local_file(save_path)
                
            self.update_status(f"已打开 {filename}")
            
        except Exception as e:
            self.show_error("预览错误", f"无法打开文件: {str(e)}")
            self.update_status("预览失败")

    def enter_directory(self, name):
        if self._ui_busy:
            self.update_status("批量操作进行中，暂不能进入目录")
            return
        if self.current_share is None:
            self.current_share = name
            self.current_path = ""
        else:
            if self.current_path:
                 self.current_path = f"{self.current_path}/{name}"
            else:
                 self.current_path = name

        self.update_status(f"正在列出 {self.current_path}...")
        threading.Thread(target=self.list_files, daemon=True).start()

    def list_files(self, fav_name=None, is_auto_jump=False):
        # 固定本次请求的连接和目录快照，并赋予递增代次
        with self._task_state_lock:
            self._directory_request_id += 1
            request_id = self._directory_request_id
            conn = self.conn
            share = self.current_share
            path = self.current_path
        try:
            with self.lock:
                files = conn.listPath(share, path)
            self.root.after(
                0,
                lambda: self.update_file_list(files, conn, share, path, request_id)
            )
        except Exception as e:
            if not self._directory_request_is_current(conn, share, path, request_id):
                return
            err_msg = str(e)
            self.show_error("列出文件错误", err_msg)
            self.update_status("列出文件失败")
            
            # Target 1: Logic for jump failures (more general)
            if fav_name or is_auto_jump:
                if fav_name:
                    # Specific check if it's likely a path error before asking for deletion
                    is_path_error = any(kw in err_msg.lower() for kw in ["not found", "no such", "path", "invalid"])
                    if is_path_error:
                        # 弹窗必须在主线程执行，这里只做调度
                        self.root.after(0, lambda n=fav_name: self._prompt_remove_favorite(n))
                
                # Always return to root for jumps to avoid stuck UI
                self.update_status("路径访问受阻，正在尝试返回根列表...")
                threading.Thread(target=self.refresh_shares, daemon=True).start()

    def _directory_request_is_current(self, conn, share, path, request_id):
        with self._task_state_lock:
            return (
                request_id == self._directory_request_id
                and self.conn is conn
                and self.current_share == share
                and self.current_path == path
            )

    def _prompt_remove_favorite(self, fav_name):
        """在主线程询问并处理可能失效的收藏路径。"""
        if messagebox.askyesno("设置提示", f"收藏路径 '{fav_name}' 可能已失效，是否从收藏夹中删除？"):
            if fav_name in self.favorites:
                del self.favorites[fav_name]
                self.save_config()
                self.refresh_favorites_ui()

    def update_file_list(self, files, conn, share, path, request_id):
        # 旧目录、旧连接或非最新请求的响应不得覆盖当前视图和路径记忆
        if not self._directory_request_is_current(conn, share, path, request_id):
            return
        self.last_share = share
        self.last_path = path
        self.save_config()

        # Update breadcrumb
        display_path = f"\\\\{self.server_ip.get()}\\{share}"
        if path:
             path_backslashes = path.replace('/', '\\')
             display_path += f"\\{path_backslashes}"
        self.path_label.config(text=display_path)


        action_state = tk.DISABLED if self._ui_busy else tk.NORMAL
        self.back_btn.config(state=tk.NORMAL)
        self.refresh_btn.config(state=tk.NORMAL)
        self.btn_delete.config(state=action_state)
        self.btn_download.config(state=action_state)
        self.btn_down_del.config(state=action_state)
        self.btn_select_all.config(state=action_state, text=f"{self.UNCHECKED} 全选")
        self._is_all_selected = False
        
        for item in self.tree.get_children():
            self.tree.delete(item)
            
        for f in files:
            if f.filename in ['.', '..']:
                continue
            
            ftype = "文件夹" if f.isDirectory else "文件"
            size = f"{f.file_size / 1024:.1f} KB" if not f.isDirectory else ""
            
            # Format time
            time_str = ""
            try:
                # Use last_write_time if available
                if hasattr(f, 'last_write_time') and f.last_write_time:
                    time_str = datetime.datetime.fromtimestamp(f.last_write_time).strftime('%Y-%m-%d %H:%M:%S')
            except Exception:
                pass
            
            # Insert item using characters to simulate checkboxes
            # Select column contains UNCHECKED by default inside a directory
            self.tree.insert("", "end", values=(f"{self.UNCHECKED} {f.filename}", size, time_str, ftype))

    def go_back(self):
        if self._ui_busy:
            self.update_status("批量操作进行中，暂不能返回")
            return
        if not self.current_share:
            return
            
        if not self.current_path:
            # Go back to share list
            self.update_status("正在返回共享列表...")
            threading.Thread(target=self.refresh_shares, daemon=True).start()
        else:
            # Go up one directory
            if '/' in self.current_path:
                self.current_path = self.current_path.rsplit('/', 1)[0]
            else:
                self.current_path = ""
            
            self.update_status(f"正在列出 {self.current_path}...")
            threading.Thread(target=self.list_files, daemon=True).start()

    def refresh_shares(self):
        try:
            with self.lock:
                shares = self.conn.listShares()
            self.root.after(0, lambda: self.show_shares(shares))
        except Exception as e:
             self.show_error("连接错误", str(e))

    def on_refresh(self):
        if self.conn is None:
            return

        if self.current_share is None:
            self.update_status("正在刷新共享列表...")
            threading.Thread(target=self.refresh_shares, daemon=True).start()
        else:
            self.update_status(f"正在刷新...")
            threading.Thread(target=self.list_files, daemon=True).start()

    def _normalize_server(self, server):
        return str(server or "").strip().casefold()

    def _stop_auto_download(self, warning=None):
        """停止任务并使旧代次失效；待删除记录保留且按服务器隔离。"""
        self.auto_download_enabled = False
        with self._task_state_lock:
            self._auto_download_generation += 1
            self._auto_file_observations.clear()
        self._update_auto_download_button()
        self.save_config()
        self.update_status(warning or "自动下载已停止")
        if warning:
            self.root.after(
                0, lambda msg=warning: messagebox.showwarning("自动下载已停止", msg))

    def _update_auto_download_button(self):
        """根据连接和开关状态更新自动下载按钮。"""
        text = "停止自动下载" if self.auto_download_enabled else "开启自动下载"
        state = tk.NORMAL if self.auto_download_enabled or self.conn is not None else tk.DISABLED
        self.auto_download_btn.config(text=text, state=state)

    def toggle_auto_download(self):
        """开启或停止固定目录的自动下载并删除。"""
        if self.auto_download_enabled:
            self._stop_auto_download()
            return

        if self.conn is None:
            messagebox.showwarning("提示", "请先连接到复印机")
            return
        if not self.current_share:
            messagebox.showwarning("提示", "请先进入需要自动下载的目录")
            return

        target_dir = self.download_save_path.get().strip()
        if not target_dir:
            messagebox.showwarning("提示", "请先选择下载保存位置")
            return
        try:
            os.makedirs(target_dir, exist_ok=True)
        except Exception as e:
            messagebox.showerror("错误", f"无法创建下载目录: {target_dir}\n{e}")
            return

        watch_display = self.current_share + (f"/{self.current_path}" if self.current_path else "")
        if not messagebox.askyesno(
            "开启自动下载",
            f"将自动下载以下目录中的已有及新增文件，并在校验成功后删除服务器原文件：\n\n"
            f"监控目录：{watch_display}\n保存位置：{target_dir}\n\n是否开启？"
        ):
            return

        self.auto_download_server = self._connected_server or self.server_ip.get().strip()
        self.auto_download_share = self.current_share
        self.auto_download_path = self.current_path
        self.auto_download_target_dir = target_dir
        self.auto_download_enabled = True
        with self._task_state_lock:
            self._auto_download_generation += 1
            self._auto_file_observations.clear()
        self._update_auto_download_button()
        self.save_config()
        self.update_status(f"自动下载监控中: {watch_display}")
        self._maybe_start_auto_download()

    def toggle_auto_startup(self):
        """切换开机自启开关，通过 autostart 模块操作系统机制。"""
        want_enable = self.auto_startup_var.get()
        exe_path = sys.executable
        try:
            if want_enable:
                autostart.enable_autostart(exe_path)
                self.auto_startup_enabled = True
                self.update_status("已开启开机自启")
            else:
                autostart.disable_autostart()
                self.auto_startup_enabled = False
                self.update_status("已关闭开机自启")
        except OSError as e:
            messagebox.showerror("错误", f"设置开机自启失败：\n{e}")
            # 回滚 UI 勾选框状态
            self.auto_startup_var.set(self.auto_startup_enabled)
            return
        self.save_config()

    def _remote_file_key(self, share, remote_path):
        # 统一斜杠并消解相对路径，避免同一文件以不同写法绕过冲突检查
        normalized_path = posixpath.normpath(
            "/" + str(remote_path or "").replace('\\', '/')).lstrip('/')
        if normalized_path == ".":
            normalized_path = ""
        return f"{str(share or '').strip().casefold()}::{normalized_path}"

    def _remote_keys_conflict(self, first, second):
        """相同路径或任意一方为另一方父目录时都视为冲突。"""
        first_share, first_path = first.split("::", 1)
        second_share, second_path = second.split("::", 1)
        if first_share != second_share:
            return False
        first_parts = [part for part in first_path.split('/') if part]
        second_parts = [part for part in second_path.split('/') if part]
        common_length = min(len(first_parts), len(second_parts))
        return first_parts[:common_length] == second_parts[:common_length]

    def _claim_remote_file(self, share, remote_path):
        """认领远端路径，阻止文件及递归目录任务交叉处理。"""
        key = self._remote_file_key(share, remote_path)
        with self._task_state_lock:
            if any(self._remote_keys_conflict(key, active) for active in self._active_remote_files):
                return False
            self._active_remote_files.add(key)
            return True

    def _release_remote_file(self, share, remote_path):
        key = self._remote_file_key(share, remote_path)
        with self._task_state_lock:
            self._active_remote_files.discard(key)

    def _maybe_start_auto_download(self):
        """仅在连接仍属于任务绑定的服务器时启动后台扫描。"""
        conn = self.conn
        server = self._connected_server
        if (not self.auto_download_enabled or not self.auto_download_share or conn is None
                or not server
                or self._normalize_server(self.auto_download_server) != self._normalize_server(server)):
            return
        with self._task_state_lock:
            if self._auto_download_running or not self.auto_download_enabled:
                return
            generation = self._auto_download_generation
            self._auto_download_running = True
        threading.Thread(
            target=self._auto_download_worker,
            args=(conn, server, generation),
            daemon=True
        ).start()

    def _auto_task_is_current(self, conn, generation, server):
        """旧连接、旧代次或其他服务器的任务均不得继续操作。"""
        with self._task_state_lock:
            return (
                self.auto_download_enabled
                and generation == self._auto_download_generation
                and self.conn is conn
                and self._normalize_server(self._connected_server) == self._normalize_server(server)
                and self._normalize_server(self.auto_download_server) == self._normalize_server(server)
            )

    def _auto_file_signature(self, entry):
        return (
            int(entry.file_size),
            float(getattr(entry, "last_write_time", 0) or 0)
        )

    def _pending_delete_is_valid(self, pending, signature, server):
        """确认服务器、远端版本和本地文件均仍匹配。"""
        if self._normalize_server(pending.get("server")) != self._normalize_server(server):
            return False
        if pending.get("size") != signature[0] or pending.get("mtime") != signature[1]:
            return False
        local_path = pending.get("local_path", "")
        try:
            return bool(local_path) and os.path.isfile(local_path) and os.path.getsize(local_path) == signature[0]
        except OSError:
            return False

    def _unique_local_path(self, target_dir, filename):
        """本地同名文件不覆盖，必要时添加时间戳和序号。"""
        filename = os.path.basename(filename)
        candidate = os.path.join(target_dir, filename)
        if not os.path.exists(candidate):
            return candidate

        stem, ext = os.path.splitext(filename)
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        index = 1
        while True:
            suffix = f"_{timestamp}" if index == 1 else f"_{timestamp}_{index}"
            candidate = os.path.join(target_dir, f"{stem}{suffix}{ext}")
            if not os.path.exists(candidate):
                return candidate
            index += 1

    def _auto_download_worker(self, conn, server, generation):
        """使用启动时的连接与代次扫描固定监控目录。"""
        try:
            if not self._auto_task_is_current(conn, generation, server):
                return

            share = self.auto_download_share
            watch_path = self.auto_download_path
            target_dir = self.auto_download_target_dir
            try:
                os.makedirs(target_dir, exist_ok=True)
                with self.lock:
                    entries = conn.listPath(share, watch_path)
            except Exception as e:
                print(f"Auto download scan failed: {e}")
                self.update_status("自动下载检查失败，稍后重试")
                return

            # 网络等待期间可能已停止、重开或切换连接，旧响应直接丢弃
            if not self._auto_task_is_current(conn, generation, server):
                return

            current = {}
            for entry in entries:
                if entry.filename in [".", ".."] or entry.isDirectory:
                    continue
                filename = os.path.basename(entry.filename)
                if not filename:
                    continue
                remote_path = f"{watch_path}/{filename}" if watch_path else filename
                key = self._remote_file_key(share, remote_path)
                current[key] = (entry, remote_path)

            pending_changed = False
            with self._task_state_lock:
                # 待删除记录按服务器和监控目录隔离，本地文件不受影响
                for key, record in list(self._auto_pending_delete.items()):
                    if (self._normalize_server(record.get("server")) == self._normalize_server(server)
                            and record.get("share") == share
                            and record.get("watch_path") == watch_path
                            and key not in current):
                        del self._auto_pending_delete[key]
                        pending_changed = True
                for key in list(self._auto_file_observations):
                    if key not in current:
                        del self._auto_file_observations[key]

            now = datetime.datetime.now().timestamp()
            ready = []
            for key, (entry, remote_path) in current.items():
                signature = self._auto_file_signature(entry)
                with self._task_state_lock:
                    pending = self._auto_pending_delete.get(key)

                pending_only = False
                if pending:
                    if self._pending_delete_is_valid(pending, signature, server):
                        pending_only = True
                    else:
                        # 本地文件已不存在或远端已换成新版本，按新文件重新处理
                        with self._task_state_lock:
                            self._auto_pending_delete.pop(key, None)
                        pending_changed = True

                if not pending_only:
                    with self._task_state_lock:
                        previous = self._auto_file_observations.get(key)
                        self._auto_file_observations[key] = signature
                    modified_time = signature[1]
                    is_stable = previous == signature or (modified_time and now - modified_time >= 60)
                    if not is_stable:
                        continue

                ready.append((key, entry, remote_path, pending_only))

            if pending_changed:
                self.root.after(0, self.save_config)

            processed_count = 0
            for key, entry, remote_path, pending_only in ready:
                if not self._auto_task_is_current(conn, generation, server):
                    break
                if self._auto_process_file(
                        conn, generation, server, share, watch_path, target_dir,
                        key, entry, remote_path, pending_only):
                    processed_count += 1

            # 仅当前任务可以触发目录刷新，避免旧任务覆盖新视图
            if (processed_count and self._auto_task_is_current(conn, generation, server)
                    and self.current_share == share and self.current_path == watch_path):
                self.list_files()
        except Exception as e:
            print(f"Auto download worker failed: {e}")
            self.update_status("自动下载失败，稍后重试")
        finally:
            with self._task_state_lock:
                self._auto_download_running = False
                generation_changed = generation != self._auto_download_generation
            # 快速停止再开启时，旧 worker 退出后立即接力新代次
            if generation_changed:
                self._maybe_start_auto_download()

    def _auto_process_file(self, conn, generation, server, share, watch_path,
                           target_dir, key, entry, remote_path, pending_only):
        """原子下载并校验单个文件，复核签名后才删除远端原文件。"""
        filename = os.path.basename(remote_path)
        if not self._auto_task_is_current(conn, generation, server):
            return False
        if not self._claim_remote_file(share, remote_path):
            return False

        try:
            signature = self._auto_file_signature(entry)
            local_path = None
            if pending_only:
                with self._task_state_lock:
                    pending = self._auto_pending_delete.get(key)
                if pending and self._pending_delete_is_valid(pending, signature, server):
                    local_path = pending["local_path"]
                else:
                    pending_only = False

            if not pending_only:
                local_path = self._unique_local_path(target_dir, filename)
                temp_path = local_path + ".part"
                try:
                    self.update_status(f"自动下载: {filename}")
                    with open(temp_path, "wb") as f:
                        with self.lock:
                            conn.retrieveFile(share, remote_path, f)
                    actual_size = os.path.getsize(temp_path)
                    if actual_size != signature[0]:
                        raise IOError(f"文件大小不一致，预期 {signature[0]}，实际 {actual_size}")
                    if not self._auto_task_is_current(conn, generation, server):
                        raise RuntimeError("自动下载任务已停止或连接已切换")
                    os.replace(temp_path, local_path)
                except Exception:
                    try:
                        if os.path.exists(temp_path):
                            os.remove(temp_path)
                    except OSError:
                        pass
                    raise

            try:
                with self.lock:
                    # 连接、代次和服务器检查与后续 SMB 调用使用同一固定连接
                    if not self._auto_task_is_current(conn, generation, server):
                        self.update_status(f"任务已切换，本地及服务器文件均已保留: {filename}")
                        return False
                    latest_entry = conn.getAttributes(share, remote_path)
                    if self._auto_file_signature(latest_entry) != signature:
                        # 下载后远端又发生变化：保留本地和远端文件，绝不删除新版本
                        with self._task_state_lock:
                            removed_pending = self._auto_pending_delete.pop(key, None) is not None
                            self._auto_file_observations.pop(key, None)
                        if removed_pending:
                            self.root.after(0, self.save_config)
                        self.update_status(f"远端文件已变化，未删除；本地文件已保留: {filename}")
                        return False
                    if not self._auto_task_is_current(conn, generation, server):
                        self.update_status(f"任务已切换，本地及服务器文件均已保留: {filename}")
                        return False
                    conn.deleteFiles(share, remote_path)
            except Exception as delete_error:
                with self._task_state_lock:
                    self._auto_pending_delete[key] = {
                        "server": server,
                        "share": share,
                        "watch_path": watch_path,
                        "remote_path": remote_path,
                        "size": signature[0],
                        "mtime": signature[1],
                        "local_path": local_path
                    }
                self.root.after(0, self.save_config)
                print(f"Auto delete failed for {remote_path}: {delete_error}")
                self.update_status(f"已下载 {filename}，服务器删除失败，稍后重试")
                return False

            with self._task_state_lock:
                removed_pending = self._auto_pending_delete.pop(key, None) is not None
                self._auto_file_observations.pop(key, None)
            if removed_pending:
                self.root.after(0, self.save_config)
            self.update_status(f"自动处理完成: {filename}")
            return True
        except Exception as e:
            print(f"Auto download failed for {remote_path}: {e}")
            self.update_status(f"自动下载失败，稍后重试: {filename}")
            return False
        finally:
            self._release_remote_file(share, remote_path)

    def _enter_busy(self):
        """进入批量操作状态：标记忙碌并禁用操作按钮。"""
        self._ui_busy = True
        for btn in (self.btn_delete, self.btn_download, self.btn_down_del, self.btn_select_all):
            btn.config(state=tk.DISABLED)

    def _exit_busy(self):
        """退出批量操作状态：在主线程恢复按钮。"""
        self._ui_busy = False
        for btn in (self.btn_delete, self.btn_download, self.btn_down_del, self.btn_select_all):
            btn.config(state=tk.NORMAL)

    def _run_busy_task(self, func, *args):
        """在工作线程执行批量任务，无论成功失败都恢复 UI 状态。"""
        try:
            func(*args)
        finally:
            self.root.after(0, self._exit_busy)

    def execute_action(self, mode):
        # 动作只依据勾选状态，不再依赖行选中（全选按钮不会产生 selection）
        # mode passed as argument
        
        # 收集所有打勾的文件
        files_to_process = []
        has_folder = False
        for item_id in self.tree.get_children():
            item = self.tree.item(item_id)
            name_val = str(item['values'][0])
            if name_val.startswith(self.CHECKED):
                if item['values'][3] == "文件夹":  # Type is now at index 3
                    has_folder = True
                
                filename = name_val.split(" ", 1)[1] if " " in name_val else name_val
                files_to_process.append(filename)
        
        if not files_to_process:
            msg = "未选择文件。"
            messagebox.showinfo("提示", msg)
            return

        # 仅删除模式
        if mode == "仅删除":
            if not messagebox.askyesno("确认删除", f"确定要永久删除选中的 {len(files_to_process)} 个文件/文件夹吗？\n此操作不可恢复！"):
                return
            self._enter_busy()
            threading.Thread(target=self._run_busy_task, args=(self.perform_delete_only, files_to_process), daemon=True).start()
            return

        # 下载模式 (仅下载 或 下载并删除)
        delete_after = (mode == "下载并删除")
        
        # removed folder check warning
        
        # 获取保存路径
        target_dir = self.download_save_path.get().strip()
        if not target_dir:
            # Fallback to desktop if empty
            target_dir = os.path.join(os.path.expanduser("~"), "Desktop")
            self.download_save_path.set(target_dir)

        if not os.path.exists(target_dir):
            try:
                os.makedirs(target_dir)
            except Exception as e:
                 messagebox.showerror("错误", f"无法创建保存目录: {target_dir}\n{str(e)}")
                 return

        # 如果只包含一个文件
        if len(files_to_process) == 1:
            filename = files_to_process[0]
            self._enter_busy()
            threading.Thread(target=self._run_busy_task, args=(self.perform_download_single, filename, target_dir, delete_after), daemon=True).start()
        else:
            # 批量操作
            self._enter_busy()
            threading.Thread(target=self._run_busy_task, args=(self.perform_download_batch, files_to_process, target_dir, delete_after), daemon=True).start()

    def perform_delete_only(self, files):
        success_count = 0
        total = len(files)
        errors = []
        share = self.current_share
        base_path = self.current_path

        for index, filename in enumerate(files, 1):
            claimed = False
            try:
                self.update_status(f"正在删除 ({index}/{total}): {filename}...")
                path_to_file = filename
                if base_path:
                    path_to_file = f"{base_path}/{filename}"
                if not self._claim_remote_file(share, path_to_file):
                    errors.append(f"{filename}: 正在由其他任务处理，已跳过")
                    continue
                claimed = True
                
                is_directory = False
                try:
                    with self.lock:
                        attr = self.conn.getAttributes(share, path_to_file)
                        is_directory = attr.isDirectory
                except Exception as e:
                    print(f"Warning: cannot get attributes for {path_to_file}: {e}")

                if is_directory:
                    self.delete_directory_recursive(share, path_to_file)
                else:
                    with self.lock:
                        self.conn.deleteFiles(share, path_to_file)
                
                success_count += 1
            except Exception as e:
                errors.append(f"{filename}: {str(e)}")
            finally:
                if claimed:
                    self._release_remote_file(share, path_to_file)
        
        self.update_status(f"删除完成。成功: {success_count}/{total}")
        
        # Refresh list if any success
        if success_count > 0:
            self.list_files()
            
        if errors:
            report = f"删除完成。\n成功: {success_count}\n失败: {len(errors)}\n\n错误详情:\n" + "\n".join(errors[:5])
            self.root.after(0, lambda: messagebox.showwarning("删除报告", report))
        else:
             self.root.after(0, lambda: messagebox.showinfo("成功", f"成功删除 {success_count} 个文件。"))

    # --- Favorites Logic ---
    
    def add_favorite(self):
        if not self.current_share:
            messagebox.showwarning("提示", "请先进入一个共享文件夹后再进行收藏")
            return
            
        # Determine default name
        default_name = self.current_path.split('/')[-1] if self.current_path else self.current_share
        
        # Simple input dialog
        name = simpledialog.askstring("添加收藏", "请输入收藏文件夹名称:", initialvalue=default_name)
        
        if name:
            self.favorites[name] = {
                "share": self.current_share,
                "path": self.current_path
            }
            self.save_config()
            self.refresh_favorites_ui()
            messagebox.showinfo("成功", f"已添加收藏: {name}")

    def refresh_favorites_ui(self):
        # Clear current buttons
        for widget in self.fav_frame.winfo_children():
            widget.destroy()
            
        if not self.favorites:
            ttk.Label(self.fav_frame, text="暂无收藏 (进入目录后点击⭐按钮添加)", foreground="gray").pack(side=tk.LEFT, padx=5)
            return

        ttk.Label(self.fav_frame, text="快捷访问:").pack(side=tk.LEFT, padx=(0, 5))
        
        for name, data in self.favorites.items():
            btn = ttk.Button(self.fav_frame, text=name, style="Fav.TButton")
            btn.pack(side=tk.LEFT, padx=2)
            
            # Left click to navigate
            btn.config(command=lambda d=data, n=name: self.go_to_favorite(d, n))
            
            # Right click to delete (bind both for cross-platform)
            btn.bind("<Button-2>", lambda e, n=name: self.delete_favorite(n)) # Mac
            btn.bind("<Button-3>", lambda e, n=name: self.delete_favorite(n)) # Win/Linux
            
    def go_to_favorite(self, data, name):
        if self._ui_busy:
            self.update_status("批量操作进行中，暂不能跳转收藏目录")
            return
        if not self.conn:
            messagebox.showwarning("提示", "请先连接到复印机")
            return
            
        self.current_share = data["share"]
        self.current_path = data["path"]
        self.update_status(f"正在跳转到收藏: {name}...")
        threading.Thread(target=self.list_files, kwargs={'fav_name': name}, daemon=True).start()
        
    def delete_favorite(self, name):
        if messagebox.askyesno("删除收藏", f"确定要删除收藏 '{name}' 吗？"):
            if name in self.favorites:
                del self.favorites[name]
                self.save_config()
                self.refresh_favorites_ui()

    def perform_download_single(self, filename, target_dir, delete_after):
        share = self.current_share
        path_to_file = f"{self.current_path}/{filename}" if self.current_path else filename
        claimed = False
        try:
            self.update_status(f"正在下载 {filename}...")
            if not self._claim_remote_file(share, path_to_file):
                raise RuntimeError("该文件正在由其他任务处理，请稍后重试")
            claimed = True

            save_path = os.path.join(target_dir, filename)
            
            is_directory = False
            try:
                with self.lock:
                    attr = self.conn.getAttributes(share, path_to_file)
                    is_directory = attr.isDirectory
            except Exception as e:
                print(f"Warning: cannot get attributes for {path_to_file}: {e}")

            if is_directory:
                self.download_directory_recursive(share, path_to_file, save_path)
            else:
                with open(save_path, 'wb') as f:
                    with self.lock:
                        self.conn.retrieveFile(share, path_to_file, f)
            
            msg = f"下载完成: {save_path}"
            if delete_after:
                if is_directory:
                    self.update_status(f"下载完成，正在删除文件夹 {filename}...")
                    self.delete_directory_recursive(share, path_to_file)
                    msg += "\n并已成功从服务器删除文件夹。"
                else:
                    self.update_status(f"下载完成，正在删除 {filename}...")
                    with self.lock:
                        self.conn.deleteFiles(share, path_to_file)
                    msg += "\n并已成功从服务器删除。"
                self.list_files()
            
            self.update_status(f"处理完成: {filename}")
            self.root.after(0, lambda: messagebox.showinfo("成功", msg))
        except Exception as e:
            self.show_error("操作错误", str(e))
            self.update_status("操作失败")
        finally:
            if claimed:
                self._release_remote_file(share, path_to_file)
        self._ui_busy = False

    def download_directory_recursive(self, share, remote_path, local_path):
        if not os.path.exists(local_path):
            os.makedirs(local_path)
            
        try:
            with self.lock:
                items = self.conn.listPath(share, remote_path)
            for item in items:
                if item.filename in ['.', '..']:
                    continue
                
                remote_item_path = os.path.join(remote_path, item.filename).replace('\\', '/')
                local_item_path = os.path.join(local_path, item.filename)
                
                if item.isDirectory:
                    self.download_directory_recursive(share, remote_item_path, local_item_path)
                else:
                    with open(local_item_path, 'wb') as f:
                        with self.lock:
                            self.conn.retrieveFile(share, remote_item_path, f)
        except Exception as e:
            print(f"Error downloading directory {remote_path}: {e}")
            raise e

    def delete_directory_recursive(self, share, remote_path):
        try:
            with self.lock:
                items = self.conn.listPath(share, remote_path)
            for item in items:
                if item.filename in ['.', '..']:
                    continue
                
                item_path = os.path.join(remote_path, item.filename).replace('\\', '/')
                
                if item.isDirectory:
                    self.delete_directory_recursive(share, item_path)
                else:
                    with self.lock:
                        self.conn.deleteFiles(share, item_path)
            
            with self.lock:
                self.conn.deleteDirectory(share, remote_path)
        except Exception as e:
            print(f"Error deleting directory {remote_path}: {e}")
            raise e

    def perform_download_batch(self, files, target_dir, delete_after):
        success_count = 0
        total = len(files)
        errors = []
        share = self.current_share
        base_path = self.current_path

        for index, filename in enumerate(files, 1):
            claimed = False
            try:
                self.update_status(f"正在处理 ({index}/{total}): {filename}...")
                path_to_file = filename
                if base_path:
                    path_to_file = f"{base_path}/{filename}"
                if not self._claim_remote_file(share, path_to_file):
                    errors.append(f"{filename}: 正在由其他任务处理，已跳过")
                    continue
                claimed = True

                save_path = os.path.join(target_dir, filename)

                is_directory = False
                try:
                    with self.lock:
                        attr = self.conn.getAttributes(share, path_to_file)
                        is_directory = attr.isDirectory
                except Exception as e:
                    print(f"Warning: cannot get attributes for {path_to_file}: {e}")

                if is_directory:
                    self.download_directory_recursive(share, path_to_file, save_path)
                else:
                    with open(save_path, 'wb') as f:
                        with self.lock:
                            self.conn.retrieveFile(share, path_to_file, f)
                
                if delete_after:
                     if is_directory:
                         self.delete_directory_recursive(share, path_to_file)
                     else:
                        with self.lock:
                            self.conn.deleteFiles(share, path_to_file)
                
                success_count += 1
            except Exception as e:
                errors.append(f"{filename}: {str(e)}")
            finally:
                if claimed:
                    self._release_remote_file(share, path_to_file)

        status_msg = f"批量处理完成。成功: {success_count}/{total}"
        if errors:
             status_msg += f" 失败: {len(errors)}"
        
        self.update_status(status_msg)
        
        if success_count > 0 and delete_after:
            self.list_files()

        report = f"处理完成。\n成功: {success_count}\n失败: {len(errors)}"
        if errors:
            report += "\n\n错误详情 (前5个):\n" + "\n".join(errors[:5])
        
        self.root.after(0, lambda: messagebox.showinfo("报告", report))
        self._ui_busy = False

    def on_closing(self):
        # 最小化到托盘 ≠ 退出，心跳和自动下载必须继续运行
        self._window_hidden = True
        self.minimize_to_tray()

    def minimize_to_tray(self):
        self.root.withdraw()
        
        # Load icon image
        icon_path = self.resource_path(APP_ICON_NAME)
        image = Image.open(icon_path) if os.path.exists(icon_path) else self.create_default_icon()
        
        # Set default action on double click (or single click depending on OS)
        menu = pystray.Menu(
            pystray.MenuItem("显示", self.show_window, default=True),
            pystray.MenuItem("退出", self.quit_window)
        )
        
        self.icon = pystray.Icon("name", image, APP_TITLE, menu)
        # Use setup callback to show notification once icon is ready
        threading.Thread(target=self.icon.run, kwargs={'setup': self.setup_tray}, daemon=True).start()

    def setup_tray(self, icon):
        icon.visible = True
        try:
            icon.notify("程序已最小化到此处，双击图标可恢复显示", COMPANY_NAME)
        except Exception as e:
            print(f"Notification failed: {e}")

    def show_window(self, icon, item):
        if not hasattr(self, 'icon') or self.icon is None:
            return
        self.icon.stop()
        self.root.after(0, self._restore_window)

    def _restore_window(self):
        """在主线程恢复窗口；心跳一直在跑，确保UI刷新恢复。"""
        self.root.deiconify()
        self._window_hidden = False
        # 保险起见：如果心跳因任何原因停了（比如连接断开重连后），重新安排
        self.schedule_heartbeat()

    def quit_window(self, icon, item):
        if not hasattr(self, 'icon') or self.icon is None:
            # icon 未就绪时仍需正确关闭
            self.pause_heartbeat()
            self.close_connection()
            self.save_config()
            self.root.destroy()
            return
        self.pause_heartbeat()
        self.close_connection()
        self.icon.stop()
        self.save_config() # Save one last time
        self.root.after(0, self.root.destroy)

    def create_default_icon(self):
        # Create a basic image if icon file not found
        width = 64
        height = 64
        color1 = (0, 0, 255)
        color2 = (255, 255, 255)
        image = Image.new('RGB', (width, height), color1)
        return image

def check_single_instance():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        s.bind(('127.0.0.1', 49152))
        return s
    except socket.error:
        return None

if __name__ == "__main__":
    _single_instance_socket = check_single_instance()
    if not _single_instance_socket:
        root = tk.Tk()
        root.withdraw()
        messagebox.showwarning("运行提示", "软件已经在运行中，请勿重复打开！")
        sys.exit(0)

    root = tk.Tk()
    app = SMBBrowserApp(root)
    root.mainloop()
