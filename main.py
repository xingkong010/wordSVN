"""
WordVCS - 程序入口 + GUI 前端
使用原生 tkinter 三栏式布局桌面应用（无需第三方 GUI 库）。
"""

import os
import sys
import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, simpledialog
from vcs_core import WordVCS
import config

# ==================== 配色 ====================

BG_DARK = "#161b22"
BG_PANEL = "#21262d"
BG_INPUT = "#0d1117"
FG_TEXT = "#c9d1d9"
FG_ACCENT = "#58a6ff"
FG_GREEN = "#3fb950"
FG_RED = "#f85149"
FG_ORANGE = "#d29922"
FG_MUTED = "#8b949e"
BORDER_COLOR = "#30363d"

WINDOW_WIDTH = 960
WINDOW_HEIGHT = 700


class WordVCSApp:
    """WordVCS 桌面应用主类"""

    def __init__(self):
        self.vcs = WordVCS()

        self.root = tk.Tk()
        self.root.title("WordVCS - 单人 Word 文档版本控制器")
        self.root.geometry(f"{WINDOW_WIDTH}x{WINDOW_HEIGHT}")
        self.root.minsize(800, 500)
        self.root.configure(bg=BG_DARK)

        self._build_ui()
        self._apply_styles()

    def _apply_styles(self):
        """应用 ttk 样式"""
        style = ttk.Style()
        style.theme_use("clam")

        style.configure("TFrame", background=BG_DARK)
        style.configure("Panel.TFrame", background=BG_PANEL)
        style.configure("TLabel", background=BG_PANEL, foreground=FG_TEXT,
                        font=("Microsoft YaHei UI", 10))
        style.configure("Title.TLabel", background=BG_PANEL, foreground=FG_ACCENT,
                        font=("Microsoft YaHei UI", 14, "bold"))
        style.configure("Subtitle.TLabel", background=BG_PANEL, foreground=FG_MUTED,
                        font=("Microsoft YaHei UI", 9))
        style.configure("Status.TLabel", background=BG_PANEL,
                        foreground=FG_GREEN,
                        font=("Consolas", 16, "bold"))
        style.configure("Muted.TLabel", background=BG_PANEL, foreground=FG_MUTED,
                        font=("Microsoft YaHei UI", 10))
        style.configure("Log.TLabel", background=BG_PANEL, foreground=FG_TEXT,
                        font=("Microsoft YaHei UI", 9))

        style.configure("Action.TButton", font=("Microsoft YaHei UI", 10, "bold"),
                        padding=(10, 8))
        style.configure("Small.TButton", font=("Microsoft YaHei UI", 9),
                        padding=(8, 4))

        style.configure("TSeparator", background=BORDER_COLOR)

    def _build_ui(self):
        """构建三栏式主界面"""
        main_frame = ttk.Frame(self.root, style="TFrame")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 左侧栏
        self._build_left_panel(main_frame)

        # 分隔线
        ttk.Separator(main_frame, orient=tk.VERTICAL).pack(
            side=tk.LEFT, fill=tk.Y, padx=0, pady=5)

        # 中间栏
        self._build_mid_panel(main_frame)

        # 分隔线
        ttk.Separator(main_frame, orient=tk.VERTICAL).pack(
            side=tk.LEFT, fill=tk.Y, padx=0, pady=5)

        # 右侧栏
        self._build_right_panel(main_frame)

    def _build_left_panel(self, parent):
        """左侧栏 - 功能操作按钮区"""
        frame = tk.Frame(parent, bg=BG_PANEL, width=200)
        frame.pack(side=tk.LEFT, fill=tk.Y, padx=(5, 0), pady=5)
        frame.pack_propagate(False)

        # 标题
        tk.Label(frame, text="WordVCS", bg=BG_PANEL, fg=FG_ACCENT,
                 font=("Microsoft YaHei UI", 18, "bold")).pack(pady=(15, 5))
        tk.Frame(frame, bg=BORDER_COLOR, height=1).pack(fill=tk.X, padx=10, pady=5)
        tk.Label(frame, text="操作面板", bg=BG_PANEL, fg=FG_MUTED,
                 font=("Microsoft YaHei UI", 9)).pack(pady=(0, 10))

        # 操作按钮
        buttons = [
            ("创建工作区", self._on_create_workspace, "#238636"),
            ("切换工作区", self._on_switch_workspace, "#1f6feb"),
            ("Status 状态检测", self._on_status, "#1f6feb"),
            ("Diff 差异对比", self._on_diff, "#9e6a03"),
            ("Commit 提交版本", self._on_commit, "#238636"),
            ("Revert 撤销修改", self._on_revert, "#da3633"),
            ("Log 版本日志", self._on_log, "#8957e5"),
            ("Restore 历史回退", self._on_restore_info, "#a371f7"),
            ("创建分支", self._on_create_branch, "#2b5c8a"),
            ("切换分支", self._on_switch_branch, "#5c2b8a"),
            ("版本树", self._on_version_tree, "#30363d"),
        ]

        for label, cmd, color in buttons:
            btn = tk.Button(frame, text=label, command=cmd,
                           bg=color, fg="white", activebackground=color,
                           activeforeground="white",
                           font=("Microsoft YaHei UI", 9, "bold"),
                           relief=tk.FLAT, cursor="hand2",
                           padx=10, pady=8)
            btn.pack(fill=tk.X, padx=12, pady=3)

    def _build_mid_panel(self, parent):
        """中间栏 - 状态信息"""
        frame = tk.Frame(parent, bg=BG_PANEL, width=320)
        frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        frame.pack_propagate(False)

        # 标题
        tk.Label(frame, text="状态面板", bg=BG_PANEL, fg=FG_TEXT,
                 font=("Microsoft YaHei UI", 13, "bold")).pack(
            anchor="w", padx=15, pady=(10, 5))
        tk.Frame(frame, bg=BORDER_COLOR, height=1).pack(fill=tk.X, padx=10, pady=5)

        # 状态信息区
        info_frame = tk.Frame(frame, bg=BG_PANEL)
        info_frame.pack(fill=tk.X, padx=15, pady=5)

        # 当前工作区
        tk.Label(info_frame, text="当前工作区:", bg=BG_PANEL, fg=FG_MUTED,
                 font=("Microsoft YaHei UI", 9)).grid(row=0, column=0, sticky="w", pady=3)
        self.lbl_workspace = tk.Label(info_frame, text="未绑定", bg=BG_PANEL,
                                    fg=FG_ACCENT, font=("Consolas", 13, "bold"))
        self.lbl_workspace.grid(row=1, column=0, sticky="w", padx=(10, 0))

        tk.Frame(info_frame, bg=BORDER_COLOR, height=1).grid(
            row=2, column=0, sticky="ew", pady=8)

        # 当前分支
        tk.Label(info_frame, text="当前分支:", bg=BG_PANEL, fg=FG_MUTED,
                 font=("Microsoft YaHei UI", 9)).grid(row=3, column=0, sticky="w", pady=3)
        self.lbl_branch = tk.Label(info_frame, text="--", bg=BG_PANEL,
                                    fg=FG_ACCENT, font=("Consolas", 13, "bold"))
        self.lbl_branch.grid(row=4, column=0, sticky="w", padx=(10, 0))

        tk.Frame(info_frame, bg=BORDER_COLOR, height=1).grid(
            row=5, column=0, sticky="ew", pady=8)

        # 当前版本号
        tk.Label(info_frame, text="当前版本号:", bg=BG_PANEL, fg=FG_MUTED,
                 font=("Microsoft YaHei UI", 9)).grid(row=6, column=0, sticky="w", pady=3)
        self.lbl_revision = tk.Label(info_frame, text="未初始化", bg=BG_PANEL,
                                    fg=FG_MUTED, font=("Consolas", 16, "bold"))
        self.lbl_revision.grid(row=7, column=0, sticky="w", padx=(10, 0))

        # 修改状态
        tk.Frame(info_frame, bg=BORDER_COLOR, height=1).grid(
            row=8, column=0, sticky="ew", pady=8)
        tk.Label(info_frame, text="修改状态:", bg=BG_PANEL, fg=FG_MUTED,
                 font=("Microsoft YaHei UI", 9)).grid(row=9, column=0, sticky="w", pady=3)
        self.lbl_modified = tk.Label(info_frame, text="--", bg=BG_PANEL,
                                    fg=FG_MUTED, font=("Consolas", 16, "bold"))
        self.lbl_modified.grid(row=10, column=0, sticky="w", padx=(10, 0))

        # 文档名称
        tk.Frame(info_frame, bg=BORDER_COLOR, height=1).grid(
            row=11, column=0, sticky="ew", pady=8)
        tk.Label(info_frame, text="文档名称:", bg=BG_PANEL, fg=FG_MUTED,
                 font=("Microsoft YaHei UI", 9)).grid(row=12, column=0, sticky="w", pady=3)
        self.lbl_docname = tk.Label(info_frame, text="--", bg=BG_PANEL,
                                    fg=FG_TEXT, font=("Microsoft YaHei UI", 10))
        self.lbl_docname.grid(row=13, column=0, sticky="w", padx=(10, 0))

        # 最后提交时间
        tk.Label(info_frame, text="最后提交:", bg=BG_PANEL, fg=FG_MUTED,
                 font=("Microsoft YaHei UI", 9)).grid(row=14, column=0, sticky="w", pady=3)
        self.lbl_lasttime = tk.Label(info_frame, text="--", bg=BG_PANEL,
                                     fg=FG_TEXT, font=("Microsoft YaHei UI", 10))
        self.lbl_lasttime.grid(row=15, column=0, sticky="w", padx=(10, 0))

        tk.Frame(info_frame, bg=BORDER_COLOR, height=1).grid(
            row=16, column=0, sticky="ew", pady=8)

        # 操作日志
        tk.Label(info_frame, text="操作日志:", bg=BG_PANEL, fg=FG_MUTED,
                 font=("Microsoft YaHei UI", 9)).grid(row=17, column=0, sticky="w", pady=3)

        self.log_output = scrolledtext.ScrolledText(
            frame, bg=BG_INPUT, fg=FG_TEXT,
            font=("Consolas", 9), wrap=tk.WORD,
            insertbackground=FG_TEXT, relief=tk.FLAT,
            state=tk.DISABLED, height=15, width=38,
            padx=8, pady=5,
        )
        self.log_output.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 5))

        # 底部路径
        tk.Label(frame, text="workspace:", bg=BG_PANEL, fg=FG_MUTED,
                 font=("Microsoft YaHei UI", 8)).pack(anchor="w", padx=15)
        tk.Label(frame, text=config.WORKSPACE_PARENT, bg=BG_PANEL, fg=FG_MUTED,
                 font=("Consolas", 8)).pack(anchor="w", padx=15, pady=(0, 5))

        self._append_log("WordVCS 就绪。请先点击 Checkout 初始化工作区。")

    def _build_right_panel(self, parent):
        """右侧栏 - 版本历史列表"""
        frame = tk.Frame(parent, bg=BG_PANEL, width=320)
        frame.pack(side=tk.RIGHT, fill=tk.Y, padx=(0, 5), pady=5)
        frame.pack_propagate(False)

        # 标题
        tk.Label(frame, text="版本历史", bg=BG_PANEL, fg=FG_TEXT,
                 font=("Microsoft YaHei UI", 13, "bold")).pack(
            anchor="w", padx=15, pady=(10, 3))
        tk.Frame(frame, bg=BORDER_COLOR, height=1).pack(fill=tk.X, padx=10, pady=3)
        tk.Label(frame, text="选中版本后可查看详情或回退", bg=BG_PANEL, fg=FG_MUTED,
                 font=("Microsoft YaHei UI", 8)).pack(anchor="w", padx=15, pady=(0, 5))

        # 版本列表
        self.version_listbox = tk.Listbox(
            frame, bg=BG_INPUT, fg=FG_TEXT,
            font=("Consolas", 9), selectbackground="#1f6feb",
            selectforeground="white", relief=tk.FLAT,
            activestyle="none", height=20,
        )
        self.version_listbox.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        # 绑定双击
        self.version_listbox.bind("<Double-Button-1>", lambda e: self._on_view_version())

        # 操作按钮
        tk.Button(frame, text="查看选中版本详情", command=self._on_view_version,
                 bg="#1f6feb", fg="white", activebackground="#388bfd",
                 font=("Microsoft YaHei UI", 9), relief=tk.FLAT,
                 cursor="hand2", padx=10, pady=6).pack(fill=tk.X, padx=10, pady=3)
        tk.Button(frame, text="回退到选中版本", command=self._on_do_restore,
                 bg="#a371f7", fg="white", activebackground="#bc8cff",
                 font=("Microsoft YaHei UI", 9), relief=tk.FLAT,
                 cursor="hand2", padx=10, pady=6).pack(fill=tk.X, padx=10, pady=3)

    # ==================== 工具方法 ====================

    def _append_log(self, message):
        """追加日志"""
        self.log_output.configure(state=tk.NORMAL)
        self.log_output.insert(tk.END, message + "\n")
        self.log_output.see(tk.END)
        self.log_output.configure(state=tk.DISABLED)

    def _update_status_display(self):
        """刷新状态面板"""
        st = self.vcs.status()

        if st["current_revision"] == -1:
            self.lbl_workspace.configure(text="未绑定", fg=FG_MUTED)
            self.lbl_branch.configure(text="--", fg=FG_MUTED)
            self.lbl_revision.configure(text="未初始化", fg=FG_MUTED)
            self.lbl_modified.configure(text="--", fg=FG_MUTED)
            self.lbl_docname.configure(text="--")
            self.lbl_lasttime.configure(text="--")
            return

        self.lbl_workspace.configure(
            text=st.get("workspace_name", "--"), fg=FG_ACCENT)
        self.lbl_branch.configure(
            text=st.get("current_branch", "main"), fg=FG_ACCENT)
        self.lbl_revision.configure(
            text=f"rev_{st['current_revision']:03d}", fg=FG_ACCENT)

        if st["modified"]:
            self.lbl_modified.configure(text="已修改", fg=FG_RED)
        else:
            self.lbl_modified.configure(text="无修改", fg=FG_GREEN)

        self.lbl_docname.configure(text=st.get("doc_name", "--"))
        self.lbl_lasttime.configure(text=st.get("last_commit_time", "--"))

    def _update_version_list(self):
        """刷新版本历史列表"""
        self.version_listbox.delete(0, tk.END)
        versions = self.vcs.log()

        for v in reversed(versions):
            rev = v.get("revision", 0)
            ts = v.get("timestamp", "")
            msg = v.get("message", "")
            br = v.get("branch", "main")
            if len(msg) > 22:
                msg = msg[:19] + "..."
            branch_tag = f"[{br}] " if br != "main" else ""
            display = f"rev_{rev:03d} {branch_tag}| {ts} | {msg}"
            self.version_listbox.insert(tk.END, display)

    def _get_selected_revision(self):
        """获取选中版本的版本号，未选中返回 None"""
        sel = self.version_listbox.curselection()
        if not sel:
            return None

        text = self.version_listbox.get(sel[0])
        try:
            return int(text.split("|")[0].strip().split("_")[1])
        except (IndexError, ValueError):
            return None

    # ==================== 操作处理 ====================

    def _on_create_workspace(self):
        """创建新工作区 - 弹出文件选择 + 工作区命名"""
        self._append_log("[ACTION] 创建新工作区...")

        import tkinter.filedialog as fd

        # 1. 选择源文件
        file_path = fd.askopenfilename(
            title="选择要管理的 Word 文档",
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")],
            parent=self.root
        )
        if not file_path:
            self._append_log("[CANCEL] 已取消文件选择")
            return

        file_basename = os.path.splitext(os.path.basename(file_path))[0]

        # 2. 输入工作区名称
        ws_name = simpledialog.askstring(
            "工作区名称",
            f"为该文档创建工作区\n\n源文件: {os.path.basename(file_path)}\n\n"
            f"请输入工作区名称（用于标识此文档）：",
            initialvalue=file_basename,
            parent=self.root
        )
        if not ws_name:
            self._append_log("[CANCEL] 已取消创建工作区")
            return

        # 3. 执行 checkout
        result = self.vcs.checkout(file_path, ws_name.strip())
        if result["success"]:
            self._append_log(f"[OK] {result['message']}")
            self._update_status_display()
            self._update_version_list()
            messagebox.showinfo("创建工作区成功", result["message"])
        else:
            self._append_log(f"[FAIL] {result['message']}")
            messagebox.showerror("创建工作区失败", result["message"])

    def _on_switch_workspace(self):
        """切换已有工作区"""
        workspaces = config.list_workspaces()
        if not workspaces:
            messagebox.showinfo("提示", "暂无已创建的工作区")
            return

        sel_win = tk.Toplevel(self.root)
        sel_win.title("切换工作区")
        sel_win.geometry("500x350")
        sel_win.configure(bg=BG_DARK)
        sel_win.transient(self.root)
        sel_win.grab_set()

        tk.Label(sel_win, text="选择要切换的工作区：", bg=BG_DARK,
                 fg=FG_TEXT, font=("Microsoft YaHei UI", 11)).pack(pady=(15, 10))

        listbox = tk.Listbox(sel_win, bg=BG_INPUT, fg=FG_TEXT,
                             font=("Consolas", 10), selectbackground="#1f6feb",
                             height=10)
        listbox.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)

        for ws in workspaces:
            name = ws.get("name", "")
            doc = ws.get("doc_name", "--")
            listbox.insert(tk.END, f"{name} | {doc}")

        def _do_switch():
            sel = listbox.curselection()
            if not sel:
                return
            ws_name = workspaces[sel[0]]["name"]
            sel_win.destroy()

            self._append_log(f"[ACTION] 切换工作区 [{ws_name}]...")
            result = self.vcs.load_workspace(ws_name)
            if result["success"]:
                self._append_log(f"[OK] {result['message']}")
                self._update_status_display()
                self._update_version_list()
                messagebox.showinfo("切换成功", result["message"])
            else:
                self._append_log(f"[FAIL] {result['message']}")
                messagebox.showerror("切换失败", result["message"])

        btn_frame = tk.Frame(sel_win, bg=BG_DARK)
        btn_frame.pack(fill=tk.X, padx=15, pady=10)
        tk.Button(btn_frame, text="切换", command=_do_switch,
                 bg=FG_GREEN, fg="white", font=("Microsoft YaHei UI", 10),
                 relief=tk.FLAT, padx=20, pady=5).pack(side=tk.LEFT)
        tk.Button(btn_frame, text="取消", command=sel_win.destroy,
                 bg=BG_PANEL, fg=FG_TEXT, font=("Microsoft YaHei UI", 10),
                 relief=tk.FLAT, padx=20, pady=5).pack(side=tk.RIGHT)

    def _on_status(self):
        """Status"""
        self._append_log("[ACTION] Status 状态检测...")
        st = self.vcs.status()
        rev = st.get("current_revision", -1)
        detail = st.get("detail", "未知")
        if rev >= 0:
            self._append_log(f"[STATUS] rev_{rev:03d} | {detail}")
        else:
            self._append_log(f"[STATUS] {detail}")
        self._update_status_display()

    def _on_diff(self):
        """Diff"""
        self._append_log("[ACTION] Diff 差异对比... (可能需要几秒钟)")
        self.root.update_idletasks()

        result = self.vcs.diff()
        if result["success"]:
            self._append_log("[OK] 对比完成")
            self._append_log(f"      差异文件: {result['diff_file']}")

            if messagebox.askyesno("Diff 完成",
                                   "差异对比完成！\n是否用 Word 打开查看差异？"):
                try:
                    from word_compare import open_diff_in_word
                    open_diff_in_word(result["diff_file"])
                    self._append_log("[INFO] 已在 Word 中打开差异文档")
                except Exception as e:
                    self._append_log(f"[FAIL] 打开失败: {e}")
                    messagebox.showerror("错误", f"打开差异文档失败: {e}")
        else:
            self._append_log(f"[FAIL] {result['message']}")
            if "未修改" not in result["message"]:
                messagebox.showerror("Diff 失败", result["message"])

        self._update_status_display()

    def _on_commit(self):
        """Commit"""
        if not self.vcs._is_initialized():
            self._append_log("[FAIL] 请先执行 Checkout 初始化")
            messagebox.showwarning("提示", "请先执行 Checkout 初始化工作区")
            return

        self._append_log("[ACTION] Commit 版本提交...")

        # 弹窗输入备注
        msg = simpledialog.askstring("提交版本", "请输入提交备注:",
                                     parent=self.root)

        if msg is None:
            self._append_log("[CANCEL] Commit 已取消")
            return

        result = self.vcs.commit(msg.strip() if msg else "")
        if result["success"]:
            self._append_log(f"[OK] {result['message']}")
            self._update_status_display()
            self._update_version_list()
            messagebox.showinfo("Commit 成功", result["message"])
        else:
            self._append_log(f"[FAIL] {result['message']}")
            messagebox.showerror("Commit 失败", result["message"])

    def _on_revert(self):
        """Revert"""
        self._append_log("[ACTION] Revert 撤销本地修改...")

        if messagebox.askyesno("确认撤销",
                "确定要撤销所有本地修改吗？\n\n"
                "当前文档将被恢复到上次 Commit 时的状态。\n"
                "此操作不可撤销！"):
            result = self.vcs.revert()
            if result["success"]:
                self._append_log(f"[OK] {result['message']}")
                self._update_status_display()
                messagebox.showinfo("Revert 成功", result["message"])
            else:
                self._append_log(f"[FAIL] {result['message']}")
                messagebox.showerror("Revert 失败", result["message"])
        else:
            self._append_log("[CANCEL] Revert 已取消")

    def _on_log(self):
        """Log"""
        self._append_log("[ACTION] Log 版本日志查询...")
        self._update_version_list()
        versions = self.vcs.log()
        self._append_log(f"[INFO] 共 {len(versions)} 个版本记录")
        for v in versions:
            self._append_log(
                f"  rev_{v['revision']:03d} | {v['timestamp']} | {v['message']}")

    def _on_restore_info(self):
        """Restore 提示"""
        self._append_log("[INFO] 请在右侧版本列表中选择要回退的版本")

    def _on_view_version(self):
        """查看版本详情"""
        rev_num = self._get_selected_revision()
        if rev_num is None:
            messagebox.showinfo("提示", "请先在列表中选择一个版本")
            return

        versions = self.vcs.log()
        version_info = None
        for v in versions:
            if v.get("revision") == rev_num:
                version_info = v
                break

        if version_info:
            detail = (
                f"版本号: rev_{version_info['revision']:03d}\n"
                f"时间:   {version_info['timestamp']}\n"
                f"备注:   {version_info['message']}\n"
                f"文件:   {version_info['file']}\n"
                f"大小:   {version_info.get('size_bytes', 0):,} bytes"
            )
            if "restored_from" in version_info:
                detail += f"\n来源:   回退自 rev_{version_info['restored_from']:03d}"

            self._append_log(f"[INFO] 查看版本详情 rev_{rev_num:03d}")
            messagebox.showinfo(f"版本详情 rev_{rev_num:03d}", detail)
        else:
            self._append_log(f"[FAIL] 未找到版本 rev_{rev_num:03d}")

    def _on_do_restore(self):
        """回退到选中版本"""
        rev_num = self._get_selected_revision()
        if rev_num is None:
            messagebox.showinfo("提示", "请先在列表中选择一个版本")
            return

        if messagebox.askyesno("确认回退",
                f"确定要回退到版本 rev_{rev_num:03d} 吗？\n\n"
                f"当前文档将被替换为该版本的内容。\n"
                f"回退操作将生成一个新版本记录。"):
            self._append_log(f"[ACTION] Restore 回退到 rev_{rev_num:03d}...")
            result = self.vcs.restore(rev_num)
            if result["success"]:
                self._append_log(f"[OK] {result['message']}")
                self._update_status_display()
                self._update_version_list()
                messagebox.showinfo("Restore 成功", result["message"])
            else:
                self._append_log(f"[FAIL] {result['message']}")
                messagebox.showerror("Restore 失败", result["message"])
        else:
            self._append_log("[CANCEL] Restore 已取消")

    # ==================== 分支操作 ====================

    def _on_create_branch(self):
        """创建分支"""
        if not self.vcs._is_initialized():
            messagebox.showwarning("提示", "请先执行 Checkout 初始化工作区")
            return

        # 输入分支名称
        name = simpledialog.askstring("创建分支", "请输入分支名称：",
                                       parent=self.root)
        if not name:
            self._append_log("[CANCEL] 创建分支已取消")
            return

        # 选择源版本
        versions = self.vcs.log()
        if not versions:
            messagebox.showwarning("提示", "暂无版本可创建分支")
            return

        # 弹窗选择版本
        sel_win = tk.Toplevel(self.root)
        sel_win.title("选择源版本")
        sel_win.geometry("400x350")
        sel_win.configure(bg=BG_DARK)
        sel_win.transient(self.root)
        sel_win.grab_set()

        tk.Label(sel_win, text=f"从哪个版本创建分支 [{name}]？", bg=BG_DARK,
                 fg=FG_TEXT, font=("Microsoft YaHei UI", 11)).pack(pady=(15, 10))

        listbox = tk.Listbox(sel_win, bg=BG_INPUT, fg=FG_TEXT,
                             font=("Consolas", 10), selectbackground="#1f6feb",
                             height=12)
        listbox.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)

        for v in versions:
            rev = v.get("revision", 0)
            msg = v.get("message", "")
            br = v.get("branch", "main")
            display = f"rev_{rev:03d} [{br}] | {msg[:30]}"
            listbox.insert(tk.END, display)

        def _do_create():
            sel = listbox.curselection()
            if not sel:
                return
            from_rev = versions[sel[0]]["revision"]
            sel_win.destroy()

            self._append_log(
                f"[ACTION] 创建分支 {name}（从 rev_{from_rev:03d}）...")
            result = self.vcs.create_branch(name, from_rev)
            if result["success"]:
                self._append_log(f"[OK] {result['message']}")
                messagebox.showinfo("创建分支成功", result["message"])
                self._update_version_list()
            else:
                self._append_log(f"[FAIL] {result['message']}")
                messagebox.showerror("创建分支失败", result["message"])

        btn_frame = tk.Frame(sel_win, bg=BG_DARK)
        btn_frame.pack(fill=tk.X, padx=15, pady=10)
        tk.Button(btn_frame, text="创建", command=_do_create,
                 bg=FG_GREEN, fg="white", font=("Microsoft YaHei UI", 10),
                 relief=tk.FLAT, padx=20, pady=5).pack(side=tk.LEFT)
        tk.Button(btn_frame, text="取消", command=sel_win.destroy,
                 bg=BG_PANEL, fg=FG_TEXT, font=("Microsoft YaHei UI", 10),
                 relief=tk.FLAT, padx=20, pady=5).pack(side=tk.RIGHT)

    def _on_switch_branch(self):
        """切换分支"""
        if not self.vcs._is_initialized():
            messagebox.showwarning("提示", "请先执行 Checkout 初始化工作区")
            return

        branches = self.vcs.list_branches()
        if not branches:
            messagebox.showwarning("提示", "暂无分支可切换")
            return

        # 弹窗选择分支
        sel_win = tk.Toplevel(self.root)
        sel_win.title("切换分支")
        sel_win.geometry("380x300")
        sel_win.configure(bg=BG_DARK)
        sel_win.transient(self.root)
        sel_win.grab_set()

        tk.Label(sel_win, text="选择要切换的分支：", bg=BG_DARK,
                 fg=FG_TEXT, font=("Microsoft YaHei UI", 11)).pack(pady=(15, 10))

        listbox = tk.Listbox(sel_win, bg=BG_INPUT, fg=FG_TEXT,
                             font=("Consolas", 10), selectbackground="#1f6feb",
                             height=10)
        listbox.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)

        for b in branches:
            name = b.get("name", "")
            head = b.get("head_revision", 0)
            from_rev = b.get("created_from_rev")
            info = f"{name} | head: rev_{head:03d}"
            if from_rev is not None:
                info += f" (from rev_{from_rev:03d})"
            listbox.insert(tk.END, info)

        def _do_switch():
            sel = listbox.curselection()
            if not sel:
                return
            branch_name = branches[sel[0]]["name"]
            sel_win.destroy()

            self._append_log(f"[ACTION] 切换到分支 {branch_name}...")
            result = self.vcs.switch_branch(branch_name)
            if result["success"]:
                self._append_log(f"[OK] {result['message']}")
                self._update_status_display()
                self._update_version_list()
                messagebox.showinfo("切换成功", result["message"])
            else:
                self._append_log(f"[FAIL] {result['message']}")
                messagebox.showerror("切换失败", result["message"])

        btn_frame = tk.Frame(sel_win, bg=BG_DARK)
        btn_frame.pack(fill=tk.X, padx=15, pady=10)
        tk.Button(btn_frame, text="切换", command=_do_switch,
                 bg=FG_GREEN, fg="white", font=("Microsoft YaHei UI", 10),
                 relief=tk.FLAT, padx=20, pady=5).pack(side=tk.LEFT)
        tk.Button(btn_frame, text="取消", command=sel_win.destroy,
                 bg=BG_PANEL, fg=FG_TEXT, font=("Microsoft YaHei UI", 10),
                 relief=tk.FLAT, padx=20, pady=5).pack(side=tk.RIGHT)

    # ==================== 版本树可视化 ====================

    def _on_version_tree(self):
        """打开版本树可视化窗口"""
        versions = self.vcs.log()
        if not versions:
            messagebox.showinfo("提示", "暂无版本记录，请先执行 Checkout 和 Commit")
            return

        self._append_log("[ACTION] 打开版本树可视化...")

        # 创建版本树窗口
        tree_win = tk.Toplevel(self.root)
        tree_win.title("WordVCS - 版本更新树")
        tree_win.geometry("900x520")
        tree_win.configure(bg=BG_DARK)
        tree_win.minsize(700, 400)

        # 顶部提示
        header = tk.Frame(tree_win, bg=BG_PANEL)
        header.pack(fill=tk.X, padx=10, pady=(10, 5))
        tk.Label(header, text="版本更新树", bg=BG_PANEL, fg=FG_ACCENT,
                 font=("Microsoft YaHei UI", 14, "bold")).pack(anchor="w", padx=10)
        tk.Label(header, text="鼠标悬停查看详情 | 绿色 = main 主干 | 其他颜色 = 分支 | 红色 = 回退 | 虚线 = 分叉",
                 bg=BG_PANEL, fg=FG_MUTED,
                 font=("Microsoft YaHei UI", 8)).pack(anchor="w", padx=10, pady=(0, 5))

        # Canvas 绘图区域（带滚动条）
        canvas_frame = tk.Frame(tree_win, bg=BG_DARK)
        canvas_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        h_scroll = tk.Scrollbar(canvas_frame, orient=tk.HORIZONTAL)
        h_scroll.pack(side=tk.BOTTOM, fill=tk.X)
        v_scroll = tk.Scrollbar(canvas_frame, orient=tk.VERTICAL)
        v_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        canvas = tk.Canvas(canvas_frame, bg=BG_DARK, highlightthickness=0,
                            xscrollcommand=h_scroll.set,
                            yscrollcommand=v_scroll.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        h_scroll.config(command=canvas.xview)
        v_scroll.config(command=canvas.yview)

        # 绘制版本树
        self._draw_version_tree(canvas, versions, tree_win)

    def _draw_version_tree(self, canvas, versions, parent_win):
        """在 Canvas 上绘制带分支的版本时间线树"""

        # 布局参数
        node_radius = 16
        vertical_gap = 80
        center_x = 120
        branch_offset = 240
        start_y = 50

        # 获取分支信息
        branches_info = self.vcs.list_branches()
        branch_map = {b["name"]: b for b in branches_info}

        # 为每个分支分配颜色
        branch_colors = {}
        default_colors = [FG_ACCENT, FG_ORANGE, FG_PURPLE, "#e6edf3", "#f0883e"]
        color_idx = 0
        for b in branches_info:
            if b["name"] == "main":
                branch_colors[b["name"]] = FG_GREEN
            else:
                branch_colors[b["name"]] = default_colors[color_idx % len(default_colors)]
                color_idx += 1

        # 按 revision 排序
        versions_sorted = sorted(versions, key=lambda v: v["revision"])

        # 计算总尺寸
        total_height = start_y * 2 + len(versions_sorted) * vertical_gap
        total_width = center_x + branch_offset + 550
        canvas.config(scrollregion=(0, 0, total_width, total_height))

        # Tooltip
        tooltip_win = [None]

        def _on_enter(event):
            items = canvas.find_overlapping(event.x - 5, event.y - 5,
                                            event.x + 5, event.y + 5)
            for item in items:
                tags = canvas.gettags(item)
                if "node" in tags:
                    rev_data = tags[1]
                    info = self._parse_rev_tag(rev_data)
                    if info:
                        text = (
                            f"分支:   {info.get('branch', 'main')}\n"
                            f"版本号: rev_{info['revision']:03d}\n"
                            f"时间:   {info['timestamp']}\n"
                            f"备注:   {info['message']}\n"
                            f"文件:   {info['file']}\n"
                            f"大小:   {info.get('size_bytes', 0):,} bytes"
                        )
                        if "restored_from" in info:
                            text += (f"\n\u21A9 回退自 rev_"
                                    f"{info['restored_from']:03d}")

                        tw = tk.Toplevel(parent_win)
                        tw.wm_overrideredirect(True)
                        tw.configure(bg=FG_ACCENT)
                        try:
                            tw.wm_attributes("-topmost", True)
                        except Exception:
                            pass

                        frame = tk.Frame(tw, bg=BG_INPUT, padx=8, pady=6)
                        frame.pack()

                        tk.Label(frame, text=text, bg=BG_INPUT, fg=FG_TEXT,
                                 font=("Consolas", 10), justify=tk.LEFT,
                                 padx=4, pady=2).pack()

                        x = event.x_root + 18
                        y = event.y_root + 12
                        tw.wm_geometry(f"+{x}+{y}")
                        tooltip_win[0] = tw
                    return

        def _on_leave(event):
            if tooltip_win[0]:
                try:
                    tooltip_win[0].destroy()
                except Exception:
                    pass
                tooltip_win[0] = None

        def _on_motion(event):
            if tooltip_win[0]:
                try:
                    x = event.x_root + 18
                    y = event.y_root + 12
                    tooltip_win[0].wm_geometry(f"+{x}+{y}")
                except Exception:
                    pass

        canvas.bind("<Motion>", _on_motion)

        # 找出每个分支的第一个版本索引
        branch_first_idx = {}
        for i, v in enumerate(versions_sorted):
            br = v.get("branch", "main")
            if br not in branch_first_idx:
                branch_first_idx[br] = i

        # 绘制主干竖线
        main_indices = [i for i, v in enumerate(versions_sorted)
                        if v.get("branch", "main") == "main"]
        if main_indices:
            first_main = main_indices[0]
            last_main = main_indices[-1]
            canvas.create_line(
                center_x, start_y + first_main * vertical_gap,
                center_x, start_y + last_main * vertical_gap,
                fill=BORDER_COLOR, width=2
            )

        # 绘制分叉线
        for br_name, first_idx in branch_first_idx.items():
            if br_name == "main":
                continue
            branch_info = branch_map.get(br_name, {})
            from_rev = branch_info.get("created_from_rev")
            if from_rev is None:
                continue

            # 找到 from_rev 在主干中的位置
            from_idx = None
            for i, v in enumerate(versions_sorted):
                if v["revision"] == from_rev and v.get("branch", "main") == "main":
                    from_idx = i
                    break

            if from_idx is not None:
                from_y = start_y + from_idx * vertical_gap
                to_y = start_y + first_idx * vertical_gap
                from_x = center_x
                to_x = center_x + branch_offset
                color = branch_colors.get(br_name, FG_ACCENT)
                canvas.create_line(from_x, from_y, to_x, to_y,
                                  fill=color, width=2, dash=(4, 2))
                # 分叉点标注
                canvas.create_text(
                    (from_x + to_x) / 2 + 10, (from_y + to_y) / 2 - 10,
                    text=f"\u2936 {br_name}", fill=color,
                    font=("Microsoft YaHei UI", 8), anchor="w"
                )

        # 绘制每个版本节点
        for i, v in enumerate(versions_sorted):
            y = start_y + i * vertical_gap
            rev = v.get("revision", 0)
            ts = v.get("timestamp", "")
            msg = v.get("message", "")
            branch = v.get("branch", "main")
            is_restore = "restored_from" in v

            # 节点位置
            if branch == "main":
                x = center_x
            else:
                x = center_x + branch_offset

            # 节点颜色
            if is_restore:
                node_color = FG_RED
            else:
                node_color = branch_colors.get(branch, FG_GREEN)

            tag = f"rev_{rev}_data"

            # 分支内连接线
            next_idx = None
            for j in range(i + 1, len(versions_sorted)):
                if versions_sorted[j].get("branch", "main") == branch:
                    next_idx = j
                    break
            if next_idx is not None:
                next_y = start_y + next_idx * vertical_gap
                canvas.create_line(x, y, x, next_y,
                                  fill=BORDER_COLOR, width=2)

            # 节点圆圈
            canvas.create_oval(
                x - node_radius, y - node_radius,
                x + node_radius, y + node_radius,
                fill=node_color, outline=BORDER_COLOR, width=2,
                tags=("circle", tag)
            )
            canvas.create_text(
                x, y, text=str(rev),
                fill="white", font=("Consolas", 10, "bold"),
                tags=("circle", tag)
            )

            # 悬停区域
            hit_box = canvas.create_rectangle(
                x - node_radius - 2, y - node_radius - 2,
                x + node_radius + 2, y + node_radius + 2,
                fill="", outline="", tags=("node", tag)
            )
            canvas.tag_bind(hit_box, "<Enter>", _on_enter)
            canvas.tag_bind(hit_box, "<Leave>", _on_leave)

            # 右侧文字
            text_x = x + node_radius + 20

            # 版本号 + 分支名
            branch_label = branch if branch != "main" else ""
            canvas.create_text(
                text_x, y - 18,
                text=f"rev_{rev:03d}  {branch_label}",
                fill=FG_ACCENT, font=("Consolas", 11, "bold"),
                anchor="w", tags=("label_text", tag)
            )

            # 时间戳
            canvas.create_text(
                text_x + 200, y - 18,
                text=ts,
                fill=FG_MUTED, font=("Consolas", 9),
                anchor="w", tags=("label_text", tag)
            )

            # 备注
            display_msg = msg
            if len(display_msg) > 55:
                display_msg = display_msg[:52] + "..."
            if is_restore:
                display_msg = f"\u21A9 {display_msg}"

            canvas.create_text(
                text_x, y + 8,
                text=display_msg,
                fill=FG_TEXT, font=("Microsoft YaHei UI", 9),
                anchor="w", tags=("label_text", tag)
            )

            # 文字区域悬停
            text_box = canvas.create_rectangle(
                text_x - 5, y - 32, text_x + 500, y + 26,
                fill="", outline="", tags=("node", tag)
            )
            canvas.tag_bind(text_box, "<Enter>", _on_enter)
            canvas.tag_bind(text_box, "<Leave>", _on_leave)

        # 底部统计
        stat_y = start_y + len(versions_sorted) * vertical_gap + 20
        total_text = f"共 {len(versions_sorted)} 个版本"
        branch_count = len(branch_first_idx)
        if branch_count > 1:
            total_text += f"，{branch_count} 个分支"
        canvas.create_text(center_x - 40, stat_y, text=total_text,
                           fill=FG_MUTED, font=("Microsoft YaHei UI", 9),
                           anchor="w")

        # 图例
        legend_y = stat_y + 25
        lx = center_x - 40
        for br_name, color in branch_colors.items():
            canvas.create_oval(lx - 6, legend_y - 6, lx + 6, legend_y + 6,
                              fill=color, outline=BORDER_COLOR)
            canvas.create_text(lx + 15, legend_y, text=br_name,
                              fill=FG_TEXT, font=("Microsoft YaHei UI", 8),
                              anchor="w")
            lx += 100

        canvas.config(scrollregion=(0, 0, total_width, legend_y + 40))

    def _parse_rev_tag(self, tag):
        """从 tag 中解析出版本信息"""
        versions = self.vcs.log()
        try:
            rev_num = int(tag.split("_")[1])
        except (IndexError, ValueError):
            return None
        for v in versions:
            if v.get("revision") == rev_num:
                return v
        return None

    def run(self):
        """启动应用"""
        self.root.mainloop()


if __name__ == "__main__":
    app = WordVCSApp()
    app.run()
