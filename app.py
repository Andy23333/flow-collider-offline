# -*- coding: utf-8 -*-
"""
流水碰撞脱敏工具 - 图形界面
双击运行，选择流水文件后，既可"脱敏 + 资金碰撞"，也可"按时间合并分文件"。
全流程本地离线，不联网、不上传任何数据。
"""
import os
import sys
import queue
import threading
import subprocess

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# 核心引擎与 GUI 在同一目录
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import flow_collider as fc

APP_TITLE = "流水碰撞脱敏工具  v1.5"
DESC = ("选好文件后，可直接选择两种处理：① 脱敏 + 资金碰撞（导出假名脱敏文件与资金网络）；"
        "② 合并流水（把表头相同的分文件按时间排序、重编序号合成一份）。\n"
        "两种方式共用同一份文件列表，合并输出目录默认跟随最近所选文件夹，全程本机离线完成。")

# 支持的 Excel 扩展名（引擎基于 xlsx 的 zip/xml 结构，仅支持 xlsx/xlsm）
EXCEL_EXTS = (".xlsx", ".xlsm")

# 合并结果固定文件名（放在用户指定的“输出目录”下）
MERGE_OUT_NAME = "合并流水结果.xlsx"
GENERATED_NAMES = {MERGE_OUT_NAME.lower()}


class App:
    def __init__(self, root):
        self.root = root
        root.title(APP_TITLE)
        root.geometry("860x780")
        self.files = []            # list[(path, label)]，脱敏与合并共用
        self.msgq = queue.Queue()
        self.running = False
        self.last_result = ""      # 最后一次结果路径（目录或文件），供"打开结果"使用

        # 合并选项
        self.timevar = tk.StringVar(value="")
        self.seqvar = tk.StringVar(value="")
        self.ordervar = tk.StringVar(value="升序（从早到晚）")

        # 合并输出目录状态
        self.outvar = tk.StringVar(value="")            # 脱敏结果目录
        self.merge_outdir_var = tk.StringVar(value="")  # 合并输出目录（界面展示）
        self.out_status_var = tk.StringVar(value="")
        self.merge_auto = True                          # True=默认跟随所选文件夹；False=手动固定
        self.manual_outdir = ""                         # 手动指定的目录
        self.src_folders = []                           # 用户选择过的来源文件夹（最近一次在末尾）
        self.generated_outputs = set()                  # 本程序生成过的输出文件绝对路径
        self._setting_out = False                       # 防止程序设值触发 trace

        self._build_ui()
        self.merge_outdir_var.trace_add("write", self._on_out_var_write)
        self._refresh_merge_outdir()
        self._poll()

    def _build_ui(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        # 顶部说明
        top = ttk.Frame(self.root, padding=(14, 10))
        top.pack(fill="x")
        ttk.Label(top, text=APP_TITLE, font=("Microsoft YaHei UI", 16, "bold")).pack(anchor="w")
        ttk.Label(top, text=DESC, font=("Microsoft YaHei UI", 9),
                  foreground="#555", justify="left").pack(anchor="w", pady=(4, 0))

        # ① 文件区（脱敏 / 合并共用）
        frm = ttk.LabelFrame(self.root, text=" ① 选择流水文件（脱敏与合并共用，可多选） ", padding=10)
        frm.pack(fill="both", padx=14, pady=(8, 4))
        btns = ttk.Frame(frm)
        btns.pack(fill="x")
        ttk.Button(btns, text="添加文件…", command=self.add_files, width=13).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="添加文件夹…", command=self.add_folder, width=14).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="移除选中", command=self.remove_sel, width=12).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="清空", command=self.clear_files, width=8).pack(side="left")

        listfrm = ttk.Frame(frm)
        listfrm.pack(fill="both", expand=True, pady=(8, 0))
        self.listbox = tk.Listbox(listfrm, height=7, font=("Microsoft YaHei UI", 10),
                                  selectmode="extended")
        sb = ttk.Scrollbar(listfrm, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=sb.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        ttk.Label(frm, text="提示：“添加文件夹”会递归扫描所有 Excel（含子文件夹），并自动跳过临时文件、结果目录和本程序生成的合并结果文件。",
                  font=("Microsoft YaHei UI", 8), foreground="#888").pack(anchor="w", pady=(4, 0))

        # ② 输出设置
        outfrm = ttk.LabelFrame(self.root, text=" ② 输出设置 ", padding=10)
        outfrm.pack(fill="x", padx=14, pady=4)
        r1 = ttk.Frame(outfrm)
        r1.pack(fill="x", pady=(0, 6))
        ttk.Label(r1, text="脱敏结果目录：", font=("Microsoft YaHei UI", 10), width=14).pack(side="left")
        ttk.Entry(r1, textvariable=self.outvar, font=("Microsoft YaHei UI", 10)).pack(
            side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(r1, text="浏览…", command=self.choose_out, width=9).pack(side="right")

        r2 = ttk.Frame(outfrm)
        r2.pack(fill="x")
        ttk.Label(r2, text="合并输出目录：", font=("Microsoft YaHei UI", 10), width=14).pack(side="left")
        ttk.Entry(r2, textvariable=self.merge_outdir_var, font=("Microsoft YaHei UI", 10)).pack(
            side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(r2, text="浏览…", command=self.choose_merge_out, width=8).pack(side="left", padx=(0, 4))
        ttk.Button(r2, text="恢复默认", command=self.reset_merge_out, width=10).pack(side="left")
        ttk.Label(outfrm, textvariable=self.out_status_var, font=("Microsoft YaHei UI", 8),
                  foreground="#2F5496", wraplength=800, justify="left").pack(anchor="w", pady=(5, 0))

        # ③ 合并选项
        cfg = ttk.LabelFrame(self.root, text=" ③ 合并选项（仅“合并流水”时使用） ", padding=10)
        cfg.pack(fill="x", padx=14, pady=4)
        c1 = ttk.Frame(cfg)
        c1.pack(fill="x", pady=(0, 6))
        ttk.Label(c1, text="时间列：", font=("Microsoft YaHei UI", 10), width=8).pack(side="left")
        self.timeCombo = ttk.Combobox(c1, textvariable=self.timevar, width=20, state="normal")
        self.timeCombo.pack(side="left", padx=(0, 10))
        ttk.Label(c1, text="序号列：", font=("Microsoft YaHei UI", 10), width=8).pack(side="left")
        self.seqCombo = ttk.Combobox(c1, textvariable=self.seqvar, width=20, state="normal")
        self.seqCombo.pack(side="left", padx=(0, 10))
        ttk.Label(c1, text="时间顺序：", font=("Microsoft YaHei UI", 10)).pack(side="left")
        ttk.Combobox(c1, textvariable=self.ordervar, width=16, state="readonly",
                     values=["升序（从早到晚）", "降序（从晚到早）"]).pack(side="left")
        ttk.Label(cfg, text="时间列/序号列会在添加文件后自动识别填入，一般不用改；留空=自动识别。"
                            "合并要求各分文件表头完全一致。",
                  font=("Microsoft YaHei UI", 8), foreground="#888").pack(anchor="w", pady=(2, 0))

        # ④ 执行区
        opfrm = ttk.Frame(self.root, padding=(14, 6))
        opfrm.pack(fill="x")
        self.runbtn = ttk.Button(opfrm, text="▶ 开始脱敏与碰撞", command=self.start, width=20)
        self.runbtn.pack(side="left")
        self.mergeBtn = ttk.Button(opfrm, text="▶ 开始合并流水", command=self.start_merge, width=18)
        self.mergeBtn.pack(side="left", padx=10)
        self.openbtn = ttk.Button(opfrm, text="打开结果", command=self.open_result,
                                  width=12, state="disabled")
        self.openbtn.pack(side="left", padx=(10, 0))

        # ⑤ 日志区
        logfrm = ttk.LabelFrame(self.root, text=" ④ 运行日志 ", padding=8)
        logfrm.pack(fill="both", expand=True, padx=14, pady=(4, 12))
        self.logtxt = tk.Text(logfrm, height=9, font=("Consolas", 10), wrap="word",
                              bg="#FBFBFB", fg="#222")
        lsb = ttk.Scrollbar(logfrm, orient="vertical", command=self.logtxt.yview)
        self.logtxt.configure(yscrollcommand=lsb.set)
        self.logtxt.pack(side="left", fill="both", expand=True)
        lsb.pack(side="right", fill="y")

        self._log("就绪。添加文件后，选择“开始脱敏与碰撞”或“开始合并流水”。")

    # ---------- 合并输出目录：默认 / 手动 ----------
    def _note_source_folder(self, folder):
        """记录来源文件夹；重复选择时移到末尾，表示“最近一次选择”。"""
        folder = os.path.abspath(folder)
        if folder in self.src_folders:
            self.src_folders.remove(folder)
        self.src_folders.append(folder)

    def _default_merge_outdir(self):
        """默认输出目录 = 最近一次所选文件夹；没选过文件夹则取首个文件所在目录。"""
        if self.src_folders:
            return self.src_folders[-1]
        if self.files:
            d = os.path.dirname(os.path.abspath(self.files[0][0]))
            return d or ""
        return ""

    def _effective_merge_outdir(self):
        if (not self.merge_auto) and self.manual_outdir:
            return self.manual_outdir
        return self._default_merge_outdir()

    def _update_out_status(self):
        d = self.merge_outdir_var.get().strip()
        mode = "默认·自动跟随最近所选文件夹" if self.merge_auto else "手动指定（已固定）"
        full = os.path.join(d, MERGE_OUT_NAME) if d else "（尚未确定）"
        self.out_status_var.set("当前：%s ｜ 目录：%s ｜ 输出文件：%s" %
                                (mode, d or "（空）", full))

    def _refresh_merge_outdir(self):
        """重算并展示输出目录；自动模式下每次来源变化都会更新，避免沿用旧选择。"""
        self._setting_out = True
        try:
            self.merge_outdir_var.set(self._effective_merge_outdir())
        finally:
            self._setting_out = False
        self._update_out_status()

    def _on_out_var_write(self, *args):
        """用户直接改输入框 = 手动指定。"""
        if self._setting_out:
            return
        val = self.merge_outdir_var.get().strip()
        if not val:
            return
        self.manual_outdir = val
        self.merge_auto = False
        self._update_out_status()

    def choose_merge_out(self):
        d = filedialog.askdirectory(title="选择合并输出目录")
        if d:
            self.manual_outdir = os.path.abspath(d)
            self.merge_auto = False
            self._setting_out = True
            try:
                self.merge_outdir_var.set(self.manual_outdir)
            finally:
                self._setting_out = False
            self._update_out_status()
            self._log("已手动指定合并输出目录：%s" % self.manual_outdir)

    def reset_merge_out(self):
        self.merge_auto = True
        self.manual_outdir = ""
        self._refresh_merge_outdir()
        self._log("已恢复默认：合并输出目录跟随最近所选文件夹 → %s" %
                  (self.merge_outdir_var.get() or "（空）"))

    def _is_generated_output(self, path):
        """判断是否为程序生成的输出文件（合并结果 / 结果目录内文件），避免被当成输入。"""
        base = os.path.basename(path).lower()
        if base in GENERATED_NAMES:
            return True
        ap = os.path.abspath(path)
        if ap in self.generated_outputs:
            return True
        for seg in ap.split(os.sep):
            if "碰撞结果" in seg or "脱敏结果" in seg or "合并结果" in seg:
                return True
        return False

    # ---------- 文件操作 ----------
    def _after_add(self):
        """文件有变化后：自动识别表头填充合并列下拉。"""
        if self.files and not self.timeCombo["values"]:
            try:
                h, _ = fc.read_xlsx(self.files[0][0])
                opts = [""] + list(h)
                self.timeCombo["values"] = opts
                self.seqCombo["values"] = opts
                self.timevar.set(fc.detect_time_col(h) or "")
                self.seqvar.set(fc.detect_seq_col(h) or "")
                self._log("已识别表头：时间列=%s，序号列=%s" %
                          (self.timevar.get() or "未识别", self.seqvar.get() or "未识别"))
            except Exception as e:
                self._log("读取表头失败：%s" % e)

    def add_files(self):
        paths = filedialog.askopenfilenames(
            title="选择流水文件", filetypes=[("Excel 工作簿", "*.xlsx"), ("所有文件", "*.*")])
        first_added = None
        added_dirs = []
        for p in paths:
            if self._is_generated_output(p):
                self._log("跳过程序生成的输出文件：%s" % os.path.basename(p))
                continue
            if not any(f[0] == p for f in self.files):
                label = os.path.splitext(os.path.basename(p))[0]
                self.files.append((p, label))
                self.listbox.insert("end", "%s   ←   %s" % (label, p))
                if first_added is None:
                    first_added = p
                added_dirs.append(os.path.dirname(os.path.abspath(p)))
        if first_added:
            if not self.outvar.get():
                self.outvar.set(os.path.join(os.path.dirname(first_added), "碰撞脱敏结果"))
            for d in added_dirs:
                self._note_source_folder(d)
            self._refresh_merge_outdir()
            self._after_add()

    def add_folder(self):
        folder = filedialog.askdirectory(title="选择包含流水文件的文件夹")
        if not folder:
            return
        folder = os.path.abspath(folder)
        # 每次选择/更改文件夹，默认输出目录立即切到该文件夹（自动模式下）
        self._note_source_folder(folder)
        self._refresh_merge_outdir()

        out_dir = self.outvar.get().strip()
        added, skipped, skipped_out = 0, 0, 0
        seen = {f[0] for f in self.files}
        for root, dirs, files in os.walk(folder):
            dirs[:] = [d for d in dirs
                       if not d.startswith(".")
                       and "碰撞结果" not in d and "脱敏结果" not in d
                       and "合并结果" not in d]
            if out_dir and os.path.abspath(root) == os.path.abspath(out_dir):
                continue
            for fn in files:
                if fn.startswith("~$"):
                    continue
                if not fn.lower().endswith(EXCEL_EXTS):
                    continue
                p = os.path.join(root, fn)
                if self._is_generated_output(p):
                    skipped_out += 1
                    continue
                if p in seen:
                    skipped += 1
                    continue
                label = os.path.splitext(fn)[0]
                rel = os.path.relpath(p, folder)
                reldir = os.path.dirname(rel)
                if reldir:
                    label = reldir.replace("\\", "/") + "/" + label
                self.files.append((p, label))
                self.listbox.insert("end", "%s   ←   %s" % (label, p))
                seen.add(p)
                added += 1
        if added:
            if not self.outvar.get():
                self.outvar.set(os.path.join(folder, "碰撞脱敏结果"))
            self._log("从文件夹添加 %d 个 Excel%s%s。" %
                      (added,
                       "，跳过 %d 个已存在文件" % skipped if skipped else "",
                       "，跳过 %d 个生成的结果文件" % skipped_out if skipped_out else ""))
            self._after_add()
        else:
            messagebox.showinfo("未找到文件",
                                "该文件夹下没有可添加的 Excel 文件%s。" %
                                ("（已存在的文件/生成的结果会自动跳过）" if (skipped or skipped_out) else ""))
        self._refresh_merge_outdir()

    def remove_sel(self):
        for i in reversed(self.listbox.curselection()):
            self.listbox.delete(i)
            del self.files[i]
        self._refresh_merge_outdir()

    def clear_files(self):
        self.listbox.delete(0, "end")
        self.files.clear()
        # 清空来源记忆，避免沿用旧选择；手动指定则保留用户意图
        self.src_folders.clear()
        self._refresh_merge_outdir()

    def choose_out(self):
        d = filedialog.askdirectory(title="选择脱敏结果输出目录")
        if d:
            self.outvar.set(d)

    def open_result(self):
        p = self.last_result
        if not p:
            return
        try:
            if os.path.isfile(p):
                subprocess.Popen(["explorer", "/select,", os.path.abspath(p)])
            elif os.path.isdir(p):
                os.startfile(p)
        except Exception:
            try:
                target = os.path.dirname(p) if os.path.isfile(p) else p
                os.startfile(target)
            except Exception:
                pass

    # ---------- 通用忙碌状态 ----------
    def _busy(self, busy):
        state = "disabled" if busy else "normal"
        self.runbtn.configure(state=state, text="处理中…" if busy else "▶ 开始脱敏与碰撞")
        self.mergeBtn.configure(state=state, text="合并中…" if busy else "▶ 开始合并流水")
        self.openbtn.configure(state="disabled" if busy else "normal")

    def _log(self, msg):
        self.logtxt.insert("end", msg + "\n")
        self.logtxt.see("end")

    # ---------- 脱敏与碰撞 ----------
    def start(self):
        if self.running:
            return
        if len(self.files) < 2:
            messagebox.showwarning("提示", "请至少选择 2 个流水文件才能进行碰撞。")
            return
        out = self.outvar.get().strip()
        if not out:
            messagebox.showwarning("提示", "请设置脱敏结果输出目录。")
            return
        self.running = True
        self._busy(True)
        self.logtxt.delete("1.0", "end")
        self._log("=" * 50)
        t = threading.Thread(target=self._worker, args=(list(self.files), out), daemon=True)
        t.start()

    def _worker(self, files, out):
        def lg(m):
            self.msgq.put(("log", str(m)))
        try:
            c = fc.FlowCollider(log=lg)
            for path, label in files:
                c.add_file(path, label)
            c.build()
            c.collide()
            summary_path = c.export(out)
            self.msgq.put(("done", summary_path))
        except Exception:
            import traceback
            self.msgq.put(("error", ("脱敏与碰撞", traceback.format_exc())))

    # ---------- 合并流水 ----------
    def start_merge(self):
        if self.running:
            return
        # 1) 确定输出目录：界面值优先，为空则回退到默认，再为空则报错
        out_dir = self.merge_outdir_var.get().strip()
        if not out_dir:
            out_dir = self._default_merge_outdir()
            if out_dir:
                self.merge_auto = True
                self.manual_outdir = ""
                self._setting_out = True
                try:
                    self.merge_outdir_var.set(out_dir)
                finally:
                    self._setting_out = False
                self._update_out_status()
        if not out_dir:
            messagebox.showwarning("提示", "请设置合并输出目录：先添加文件/文件夹，或点“浏览…”手动选择。")
            return
        out_dir = os.path.abspath(out_dir)
        try:
            if not os.path.isdir(out_dir):
                os.makedirs(out_dir, exist_ok=True)
        except Exception as e:
            messagebox.showerror("错误", "无法创建合并输出目录：\n%s" % e)
            return
        out = os.path.join(out_dir, MERGE_OUT_NAME)

        # 2) 过滤掉可能混进来的生成输出文件，避免表头不一致
        paths = [(p, l) for (p, l) in self.files
                 if os.path.abspath(p) != os.path.abspath(out)
                 and not self._is_generated_output(p)]
        if len(paths) < 2:
            messagebox.showwarning("提示", "可用于合并的分文件不足 2 个（生成的结果文件已自动排除）。")
            return
        if len(paths) < len(self.files):
            self._log("已自动排除 %d 个非分文件（生成的结果文件）。" % (len(self.files) - len(paths)))

        self.running = True
        self._busy(True)
        self.logtxt.delete("1.0", "end")
        self._log("合并输出目录：%s" % out_dir)
        args = dict(
            paths=[p for p, _ in paths],
            out=out,
            time_col=self.timevar.get().strip() or None,
            seq_col=self.seqvar.get().strip() or None,
            ascending=self.ordervar.get().startswith("升序"),
        )
        t = threading.Thread(target=self._merge_worker, args=(args,), daemon=True)
        t.start()

    def _merge_worker(self, args):
        def lg(m):
            self.msgq.put(("log", str(m)))
        try:
            res = fc.merge_files(
                args["paths"], args["out"],
                time_col=args["time_col"], seq_col=args["seq_col"],
                ascending=args["ascending"], log=lg)
            self.msgq.put(("mergedone", res))
        except Exception:
            import traceback
            self.msgq.put(("error", ("合并流水", traceback.format_exc())))

    # ---------- 结果轮询 ----------
    def _poll(self):
        try:
            while True:
                kind, val = self.msgq.get_nowait()
                if kind == "log":
                    self._log(val)
                elif kind == "done":
                    self.running = False
                    self._busy(False)
                    self.last_result = os.path.dirname(val)
                    self._log("=" * 50)
                    self._log("✅ 脱敏与碰撞完成！结果目录：\n   " + self.last_result)
                    messagebox.showinfo("完成", "脱敏与碰撞已完成！\n\n结果目录：\n%s" % self.last_result)
                elif kind == "mergedone":
                    self.running = False
                    self._busy(False)
                    self.last_result = val["out"]
                    self.generated_outputs.add(os.path.abspath(val["out"]))
                    self._log("=" * 50)
                    self._log("✅ 合并完成：%d 个文件 → %d 条流水\n   输出：%s" %
                              (val["files"], val["rows"], val["out"]))
                    messagebox.showinfo("合并完成",
                                        "已合并 %d 个文件、共 %d 条流水。\n\n输出文件：\n%s" %
                                        (val["files"], val["rows"], val["out"]))
                elif kind == "error":
                    self.running = False
                    self._busy(False)
                    who, tb = val
                    self._log("❌ %s出错：\n%s" % (who, tb))
                    messagebox.showerror("错误", "%s过程中出错：\n%s" % (who, tb[:800]))
        except queue.Empty:
            pass
        self.root.after(150, self._poll)


def main():
    root = tk.Tk()
    try:
        root.iconbitmap(default="")
    except Exception:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
