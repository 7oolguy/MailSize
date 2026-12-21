"""MailSize GUI: scan Outlook, show count/size per year, back up selected years
to .msg files and optionally delete them from the mailbox after each backup is verified.
"Restaurar…" puts deleted emails back from such a backup (restore.py).

Tkinter (stdlib) keeps the .exe small. Scan and backup run on worker threads
and report through a queue that the Tk loop drains every 100 ms (Tk is not thread-safe).
"""
from __future__ import annotations

import functools
import os
import queue
import shutil
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

from mailsize import backup, restore
from mailsize.scanner import ScanResult, scan

BACKUP, PURGE, SKIP = backup.BACKUP, backup.PURGE, "skip"
# ✖ rather than a trash-can emoji: Tk on Windows can't draw characters outside the BMP.
MARK = {BACKUP: "☑ backup", PURGE: "✖ apagar sem backup", SKIP: "☐ não mexer"}
BACKUP_FOLDER = "Backup de emails (MailSize)"   # default destination, created inside OneDrive on first use
CONFIRM_WORD = "APAGAR"
MSG_OVERHEAD = 1.2  # a .msg is a little larger than Exchange's size for the same email


def _br(s: str) -> str:
    """Brazilian number format: 1,234.5 -> 1.234,5."""
    return s.replace(",", "\0").replace(".", ",").replace("\0", ".")


def num(n: int) -> str:
    return _br(f"{n:,}")


def human(n: float) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return _br(f"{n:,.0f} {unit}" if unit == "B" else f"{n:,.2f} {unit}")
        n /= 1024
    return str(n)


def hms(sec: float) -> str:
    sec = int(sec)
    return f"{sec // 3600}:{sec % 3600 // 60:02d}:{sec % 60:02d}" if sec >= 3600 else f"{sec // 60:02d}:{sec % 60:02d}"


class App(tk.Tk):
    """One path, top to bottom: 1 analyse, 2 mark folders, 3 pick where to save, 4 pick what to do and go.

    Built this way because people skipped the destination, clicked one time too many into "delete
    without backup", and didn't know where to start. Restore lives in its own tab; tuning knobs
    (internal domains, parallel copies) live behind "Opções…"; progress opens its own window.
    """

    def __init__(self, auto: tuple[str, list[int], str] | None = None):
        """auto = (dest, years, result_json): scan, select, back up (never delete) on screen, unattended.
        Used for visible remote test runs."""
        super().__init__()
        self.auto = auto
        self.title("MailSize: liberar espaço da caixa de email")
        # Never taller than the screen minus the taskbar: 1366x768, or 1080p at 150% scaling, leaves ~670 px.
        # The folder list takes whatever height is left.
        h = min(720, self.winfo_screenheight() - 90)
        self.geometry(f"900x{h}+{max(0, (self.winfo_screenwidth() - 900) // 2)}+10")
        self.minsize(680, min(560, h))
        self.q: queue.Queue = queue.Queue()
        self.cancel = threading.Event()
        self.running = False  # not thread.is_alive(): the worker is still alive when its result arrives
        self.scanning = False
        self.res: ScanResult | None = None
        self.actions: dict[tuple, str] = {}   # (year, folder key) -> BACKUP / PURGE / SKIP
        self.rows: dict[str, tuple] = {}      # tree iid -> node: ("mbx", name) / ("year", name, y) / (y, folder key)
        self.row_tags: dict[str, tuple] = {}  # tree iid -> its fixed tags (zebra, locked), before the action tint
        self.last = None                      # last backup/restore Stats (the log button reads .log_path)
        self.last_dest = ""
        self.prog: ProgressWindow | None = None
        self.me = ""

        cfg = load_settings()
        self.dest_var = tk.StringVar(value=cfg.get("dest") or default_dest())
        self.domains_var = tk.StringVar(value=cfg.get("domains", ""))
        self.workers_var = tk.IntVar(value=int(cfg.get("workers", backup.WORKERS)))
        self.mode_var = tk.StringVar(value="delete")   # "delete" = back up and delete, "copy" = back up only

        style = ttk.Style(self)
        style.configure("Treeview", rowheight=26, font=("Segoe UI", 10))
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))
        style.configure("Step.TLabel", font=("Segoe UI", 11, "bold"))
        style.configure("Hint.TLabel", foreground="#5a6270")
        style.configure("Warn.TLabel", foreground="#9a5b00")
        style.configure("Ok.TLabel", foreground="#1e7b34")
        style.configure("Go.TButton", font=("Segoe UI", 10, "bold"), padding=(14, 8))

        head = ttk.Frame(self, padding=(10, 8, 10, 0))
        head.pack(fill="x")
        ttk.Button(head, text="Opções…", command=self.show_options).pack(side="right")
        self.err = ttk.Label(head, text="", foreground="#b00020", wraplength=760)
        self.err.pack(side="left", fill="x")

        tabs = ttk.Notebook(self)
        tabs.pack(fill="both", expand=True, padx=10, pady=(4, 10))
        self.tabs = tabs
        main = ttk.Frame(tabs, padding=12)
        tabs.add(main, text="  Liberar espaço  ")
        rest = ttk.Frame(tabs, padding=16)
        tabs.add(rest, text="  Restaurar emails  ")

        # ---- 1. Analyse
        s1 = ttk.Frame(main)
        s1.pack(fill="x")
        self.step1 = ttk.Label(s1, text="1. Analise o Outlook", style="Step.TLabel")
        self.step1.pack(side="left")
        self.scan_btn = ttk.Button(s1, text="Analisar Outlook", command=self.toggle_scan)
        self.scan_btn.pack(side="right")
        self.scan_info = ttk.Label(main, style="Hint.TLabel", wraplength=760,
                                   text="Lê do servidor quanto cada caixa ocupa, por ano e pasta. Nada é alterado.")
        self.scan_info.pack(fill="x", pady=(2, 0))
        self.scan_bar = ttk.Progressbar(main, mode="determinate")

        # ---- 2. Mark folders
        self.step2 = ttk.Label(main, text="2. Marque o que vai para o backup", style="Step.TLabel")
        self.step2.pack(anchor="w", pady=(14, 4))
        cols = ("act", "count", "size", "share")
        tree_box = ttk.Frame(main)
        tree_box.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(tree_box, columns=cols, show="tree headings", selectmode="none", height=5)  # min rows; grows with the window
        self.tree.heading("#0", text="Caixa / Ano / Pasta")
        self.tree.column("#0", width=300, stretch=True)
        for c, label, w, anchor in (("act", "O que fazer", 170, "w"), ("count", "Emails", 90, "e"),
                                    ("size", "Tamanho", 110, "e"), ("share", "% do total", 80, "e")):
            self.tree.heading(c, text=label)
            self.tree.column(c, width=w, anchor=anchor, stretch=False)
        # Zebra rows for folders, a tinted bold band per year, gray for read-only, red for "delete without backup".
        self.tree.tag_configure("mailbox", background="#c3d6ee", foreground="#1b1f24", font=("Segoe UI", 10, "bold"))
        self.tree.tag_configure("year", background="#e3edf8", foreground="#1b1f24", font=("Segoe UI", 10, "bold"))
        self.tree.tag_configure("odd", background="#ffffff", foreground="#1b1f24")   # explicit: dark themes
        self.tree.tag_configure("even", background="#f2f4f7", foreground="#1b1f24")
        self.tree.tag_configure("locked", foreground="#8a8a8a")
        self.tree.tag_configure("purge", foreground="#b00020")
        self.tree.tag_configure("total", background="#e4e4e4", foreground="#1b1f24", font=("Segoe UI", 10, "bold"))
        scroll = ttk.Scrollbar(tree_box, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.tree.bind("<Button-1>", self.on_click)
        self.tree.bind("<Button-3>", self.on_right_click)
        self.tree.bind("<Button-2>", self.on_right_click)   # macOS right button (dev runs only)
        ttk.Label(main, style="Hint.TLabel", wraplength=760, text=(
            "Clique numa caixa, num ano ou numa pasta para marcar ☑ ou desmarcar ☐. Apagar sem backup "
            "(spam, lixo) só pelo clique direito.")).pack(fill="x", pady=(4, 0))

        # ---- 3. Where to save
        ttk.Label(main, text="3. Onde salvar o backup", style="Step.TLabel").pack(anchor="w", pady=(14, 4))
        s3 = ttk.Frame(main)
        s3.pack(fill="x")
        s3.columnconfigure(0, weight=1)
        ttk.Entry(s3, textvariable=self.dest_var).grid(row=0, column=0, sticky="ew")
        ttk.Button(s3, text="Escolher…", command=self.choose_dest).grid(row=0, column=1, padx=6)
        self.free_label = ttk.Label(s3, text="", style="Hint.TLabel", width=24)
        self.free_label.grid(row=0, column=2, sticky="w")
        self.dest_info = ttk.Label(main, text="", wraplength=760)
        self.dest_info.pack(fill="x", pady=(4, 0))
        self.dest_var.trace_add("write", lambda *_: (self.update_free(), self.refresh_buttons()))

        # ---- 4. What to do
        ttk.Label(main, text="4. O que fazer com os emails marcados", style="Step.TLabel").pack(anchor="w", pady=(14, 4))
        for value, title, desc in (
                ("delete", "Fazer backup e apagar da caixa",
                 "Libera espaço. Cada email só é apagado depois que a cópia dele foi gravada e conferida."),
                ("copy", "Só fazer backup",
                 "Nada sai da caixa e nenhum espaço é liberado. Serve para guardar uma cópia.")):
            row = ttk.Frame(main)
            row.pack(fill="x")
            ttk.Radiobutton(row, text=title, value=value, variable=self.mode_var,
                            command=self.refresh_buttons).pack(side="left")
            ttk.Label(row, text="  " + desc, style="Hint.TLabel").pack(side="left")
        self.go_hint = ttk.Label(main, text="", style="Hint.TLabel", wraplength=760, justify="left")
        self.go_hint.pack(fill="x", pady=(8, 0))
        self.go_btn = ttk.Button(main, text="", style="Go.TButton", command=self.start_backup)
        self.go_btn.pack(anchor="e", pady=(4, 0))

        # ---- Restore tab. Works without a scan: it only needs a backup folder and the Outlook profile.
        ttk.Label(rest, text="Devolver para a caixa emails que o MailSize apagou", style="Step.TLabel").pack(anchor="w")
        ttk.Label(rest, wraplength=760, justify="left", text=(
            "Escolha a pasta do backup. O MailSize mostra as pastas com emails apagados que ainda não voltaram, "
            "e cada email volta para a pasta de onde saiu, com datas, remetente e anexos. Os arquivos do backup "
            "não mudam, e rodar de novo não duplica nada.")).pack(fill="x", pady=(6, 10))
        self.rest_hint = ttk.Label(rest, text="", style="Hint.TLabel", wraplength=760)
        self.rest_hint.pack(fill="x")
        self.res_btn = ttk.Button(rest, text="Escolher a pasta do backup…", style="Go.TButton",
                                  command=self.start_restore)
        self.res_btn.pack(anchor="w", pady=(10, 0))

        self.update_free()
        self.repaint()
        self.refresh_buttons()
        self.after(100, self.poll)
        self.after(300, self.preflight)
        if auto:
            self.dest_var.set(auto[0])  # show where the unattended run writes
            self.after(500, self.toggle_scan)

    def preflight(self):
        """Warn before the first scan if classic Outlook is missing or this build has the wrong bitness."""
        from mailsize.environment import check

        env = check()
        if env.problems:
            self.err.config(text="  ".join(env.problems))
            if self.auto:
                return
            if env.needs_guidance:
                self.show_guide(env)
            else:
                messagebox.showwarning("MailSize", "\n\n".join(env.problems))

    def show_guide(self, env=None):
        """Step-by-step window for a PC without a usable classic Outlook (find it, install it, or ask IT)."""
        from mailsize.environment import check
        from mailsize.guide import GuideDialog

        self.wait_window(GuideDialog(self, env or check()))

    def show_options(self):
        """Tuning that most people never touch, kept off the main path."""
        win = tk.Toplevel(self)
        win.title("Opções")
        win.transient(self)
        win.resizable(False, False)
        body = ttk.Frame(win, padding=14)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="Domínios internos:").grid(row=0, column=0, sticky="w")
        ttk.Entry(body, textvariable=self.domains_var, width=40).grid(row=0, column=1, sticky="ew", padx=6)
        ttk.Label(body, style="Hint.TLabel", text="Separados por vírgula. Definem a categoria \"Internos\" no backup."
                  ).grid(row=1, column=1, sticky="w", padx=6, pady=(0, 8))
        ttk.Label(body, text="Cópias em paralelo:").grid(row=2, column=0, sticky="w")
        ttk.Spinbox(body, from_=1, to=12, width=5, textvariable=self.workers_var).grid(row=2, column=1, sticky="w", padx=6)
        ttk.Label(body, style="Hint.TLabel", text="Padrão 8. Mais que isso não acelera: o limite é do Exchange."
                  ).grid(row=3, column=1, sticky="w", padx=6)

        def close():
            save_settings(domains=self.domains_var.get(), workers=self.workers())
            win.destroy()

        ttk.Button(body, text="Fechar", command=close).grid(row=4, column=1, sticky="e", pady=(12, 0))
        win.protocol("WM_DELETE_WINDOW", close)

    def workers(self) -> int:
        try:
            return max(1, min(int(self.workers_var.get()), 12))
        except (tk.TclError, ValueError):
            return backup.WORKERS

    # ------------------------------------------------------------- workers

    def start(self, target):
        self.cancel.clear()
        self.running = True
        self.err.config(text="")
        self.refresh_buttons()
        threading.Thread(target=target, daemon=True).start()

    def stop(self):
        self.cancel.set()
        if self.prog:
            self.prog.stopping()

    def toggle_scan(self):
        if self.scanning:
            self.cancel.set()
            self.scan_info.config(text="Parando a análise…")
            return
        if self.running:
            return
        self.scanning = True
        self.scan_bar.config(value=0)
        self.scan_bar.pack(fill="x", pady=(4, 0), after=self.scan_info)
        self.scan_info.config(text="Analisando…")
        self.start(self.run_scan)

    def run_scan(self):
        try:
            res = scan(lambda d, t, p: self.q.put(("scan_progress", d, t, p)), self.cancel)
            self.q.put(("scanned", res))
        except Exception as e:  # Outlook missing, MAPI/COM refused, profile prompt cancelled…
            self.q.put(("error", e))

    def poll(self):
        latest = {}
        try:
            while True:
                msg = self.q.get_nowait()
                if msg[0] in ("scan_progress", "backup_progress", "restore_progress"):
                    latest[msg[0]] = msg  # only the newest progress update matters
                elif msg[0] == "scanned":
                    self.show(msg[1])
                elif msg[0] == "backed_up":
                    self.after_backup(msg[1], msg[2])
                elif msg[0] == "restored":
                    self.after_restore(msg[1])
                elif msg[0] == "error":
                    self.failed(msg[1])
        except queue.Empty:
            pass
        if m := latest.get("scan_progress"):
            _, d, t, p = m
            self.scan_bar.config(maximum=max(t, 1), value=d)
            self.scan_info.config(text=f"Analisando: {num(d)} / {num(t)} emails listados  ·  {p}")
        if m := latest.get("backup_progress"):
            self.show_stats(m[1])
        if m := latest.get("restore_progress"):
            self.show_restore_stats(m[1])
        self.after(100, self.poll)

    def failed(self, e: Exception):
        self.running = False
        if self.scanning:
            self.scanning = False
            self.scan_bar.pack_forget()
            self.scan_info.config(text="A análise falhou. Veja a mensagem acima e tente de novo.")
        if self.prog:
            self.prog.finish("Erro", "")
            self.prog.err.config(text=str(e))
        self.err.config(text=str(e))
        self.refresh_buttons()
        from mailsize.environment import check
        env = check()
        if env.needs_guidance and not self.auto:
            self.show_guide(env)
        else:
            messagebox.showerror("MailSize", f"Erro do Outlook:\n{e}")

    # ------------------------------------------------------------ results

    def show(self, res: ScanResult):
        self.running = self.scanning = False
        self.scan_bar.pack_forget()
        self.res = res
        self.actions.clear()
        self.rows.clear()
        self.row_tags.clear()
        self.tree.delete(*self.tree.get_children())
        total = res.total
        pct = lambda b: _br(f"{b / total.bytes * 100:.1f}%") if total.bytes else ""
        self.me = mailbox_owner(res)
        # Mailbox › Year › Folder: each mailbox in the profile (own, shared, Online Archive) is its own branch,
        # so one can be cleaned without touching another. The owner's mailbox comes first.
        tree: dict[str, dict[int, list]] = {}
        for y, folders in res.targets.items():
            for key in folders:
                tree.setdefault(mailbox_of(key), {}).setdefault(y, []).append(key)
        order = sorted(tree, key=lambda m: (backup.owner_address(m).lower() != self.me.lower(), m.lower()))
        for mi, mbx in enumerate(order):
            years = tree[mbx]
            m_iid = f"m{mi}"
            m_count = sum(len(res.targets[y][k]) for y in years for k in years[y])
            m_bytes = sum(s for y in years for k in years[y] for _, s in res.targets[y][k])
            self.tree.insert("", "end", iid=m_iid, text=mbx, open=True, tags=("mailbox",),
                             values=("", num(m_count), human(m_bytes), pct(m_bytes)))
            self.rows[m_iid] = ("mbx", mbx)
            self.row_tags[m_iid] = ("mailbox",)
            for y in sorted(years, reverse=True):
                y_iid = f"{m_iid}|{y}"
                y_count = sum(len(res.targets[y][k]) for k in years[y])
                y_bytes = sum(s for k in years[y] for _, s in res.targets[y][k])
                # Years start closed: a long list of folders is what made people lose the thread.
                self.tree.insert(m_iid, "end", iid=y_iid, text=str(y), open=False, tags=("year",),
                                 values=("", num(y_count), human(y_bytes), pct(y_bytes)))
                self.rows[y_iid] = ("year", mbx, y)
                self.row_tags[y_iid] = ("year",)
                for i, key in enumerate(sorted(years[y], key=lambda k: k[2].lower())):
                    msgs = res.targets[y][key]
                    size = sum(s for _, s in msgs)
                    lock = res.locked.get(key)
                    iid = f"{y_iid}|{i}"
                    tags = ("odd" if i % 2 else "even",) + (("locked",) if lock else ())
                    self.tree.insert(y_iid, "end", iid=iid, text=key[2].partition("/")[2], tags=tags,
                                     values=(f"— {lock}" if lock else "", num(len(msgs)), human(size), pct(size)))
                    if lock:
                        continue  # shown so nothing is hidden, but never backed up or deleted
                    self.rows[iid] = (y, key)
                    self.row_tags[iid] = tags
                    self.actions[(y, key)] = SKIP
        self.tree.insert("", "end", iid="total", text="Total", tags=("total",),
                         values=("", num(total.count), human(total.bytes), "100%"))
        self.repaint()
        n_mbx = len(order)
        self.scan_info.config(text=(
            ("Análise interrompida: os totais são parciais e o backup fica bloqueado até analisar até o fim."
             if res.cancelled else
             f"Pronto: {n_mbx} caixa{'s' if n_mbx != 1 else ''}, {num(total.count)} emails, {human(total.bytes)}.")
            + (f"  Lido de: {'; '.join(res.sources)}" if res.sources else "")))
        self.step1.config(text="✓ 1. Outlook analisado" if not res.cancelled else "1. Analise o Outlook")
        self.scan_btn.config(text="Analisar de novo")
        if self.me and not self.domains_var.get().strip():
            self.domains_var.set(backup_domain(self.me))
        if res.skipped:
            self.err.config(text=f"{len(res.skipped)} pasta(s) não puderam ser lidas: " + " | ".join(res.skipped[:5]))
        self.refresh_buttons()
        if self.auto:
            dest, years, _ = self.auto
            for node in list(self.rows.values()):
                if node[0] == "year" and node[2] in years:
                    self.set_node(node, BACKUP)
            self.refresh_buttons()
            self.run_backup(dest, dict(self.actions), False)

    # ------------------------------------------------------------ selection
    # A node is a mailbox ("mbx", name), a year inside a mailbox ("year", name, y) or a folder (y, key).

    def members(self, node) -> list[tuple]:
        """Folder action keys under a node (locked folders never have one)."""
        if node[0] == "mbx":
            return [k for k in self.actions if mailbox_of(k[1]) == node[1]]
        if node[0] == "year":
            return [k for k in self.actions if k[0] == node[2] and mailbox_of(k[1]) == node[1]]
        return [node]

    def set_node(self, node, action: str):
        for k in self.members(node):
            self.actions[k] = action
        self.repaint()

    def repaint(self):
        """Folders show their action; mailbox and year rows the shared one, ◐ when mixed. ✖ rows turn red."""
        for iid, node in self.rows.items():
            acts = {self.actions[k] for k in self.members(node)}
            if not acts:
                text = "— só leitura"
            elif len(acts) == 1:
                text = MARK[next(iter(acts))]
            else:
                text = "◐ misto"
            self.tree.set(iid, "act", text)
            self.tree.item(iid, tags=self.row_tags[iid] + (("purge",) if PURGE in acts else ()))
        for iid in self.tree.get_children():  # mailboxes whose folders are all locked
            if iid not in self.rows and iid != "total":
                self.tree.set(iid, "act", "— só leitura")

    def on_click(self, event):
        """A plain click only toggles backup on/off, so it can never land on "delete without backup"."""
        row = self.tree.identify_row(event.y)
        if not row or row not in self.rows or self.running or not self.res:
            return
        if "indicator" in self.tree.identify_element(event.x, event.y):
            return  # the ▸/▾ arrow only expands/collapses
        node = self.rows[row]
        acts = {self.actions[k] for k in self.members(node)}
        if acts:
            self.set_node(node, SKIP if acts == {BACKUP} else BACKUP)
        self.refresh_buttons()
        return "break"  # keep Treeview from toggling the row open/closed on a plain click

    def on_right_click(self, event):
        """Menu to pick an action directly; the only way to reach "delete without backup"."""
        row = self.tree.identify_row(event.y)
        if not row or row not in self.rows or self.running or not self.res:
            return
        node = self.rows[row]
        scope = {"mbx": " (todas as pastas desta caixa)", "year": " (todas as pastas deste ano)"}.get(node[0], "")
        menu = tk.Menu(self, tearoff=False)
        menu.add_command(label="☑ Fazer backup" + scope, command=lambda: self.pick(node, BACKUP))
        menu.add_command(label="☐ Não mexer" + scope, command=lambda: self.pick(node, SKIP))
        menu.add_separator()
        menu.add_command(label="✖ Apagar sem backup (spam, lixo)…" + scope, foreground="#b00020",
                         command=lambda: self.pick(node, PURGE))
        menu.tk_popup(event.x_root, event.y_root)

    def pick(self, node, action: str):
        if action == PURGE:
            n = sum(len(self.res.targets[y][k]) for y, k in self.members(node))
            if not messagebox.askyesno(
                    "Apagar sem backup?",
                    f"Marcar {num(n)} emails para apagar SEM cópia?\n\nUse só para spam, lixo e temporários: "
                    "eles não poderão ser restaurados pelo MailSize.", icon="warning", default="no"):
                return
        self.set_node(node, action)
        self.refresh_buttons()

    def per_mailbox(self) -> dict[str, dict[str, tuple[int, int]]]:
        """mailbox -> action -> (emails, bytes), for the confirmation dialog."""
        out: dict[str, dict[str, list]] = {}
        for (y, key), act in self.actions.items():
            if act == SKIP:
                continue
            msgs = self.res.targets[y][key]
            t = out.setdefault(mailbox_of(key), {}).setdefault(act, [0, 0])
            t[0] += len(msgs)
            t[1] += sum(s for _, s in msgs)
        return {m: {a: tuple(v) for a, v in d.items()} for m, d in out.items()}

    def selection_totals(self) -> dict[str, tuple[int, int]]:
        """action -> (emails, bytes) over the current choices."""
        out = {BACKUP: [0, 0], PURGE: [0, 0]}
        for (y, key), act in (self.actions.items() if self.res else ()):
            if act in out:
                msgs = self.res.targets[y][key]
                out[act][0] += len(msgs)
                out[act][1] += sum(s for _, s in msgs)
        return {k: tuple(v) for k, v in out.items()}

    def refresh_buttons(self):
        """The go button names exactly what will happen; the hint beside it names the next missing step."""
        res, delete = self.res, self.mode_var.get() == "delete"
        self.scan_btn.config(text="Parar análise" if self.scanning else
                             ("Analisar de novo" if res else "Analisar Outlook"),
                             state="normal" if self.scanning or not self.running else "disabled")
        self.res_btn.config(state="disabled" if self.running else "normal")
        (nb, bb), (np_, bp) = (t := self.selection_totals())[BACKUP], t[PURGE]
        if not delete:
            np_ = bp = 0   # "only back up" never deletes, so ✖ folders are left alone
        label = (f"Fazer backup e apagar {num(nb)} emails ({human(bb)})" if delete and nb else
                 f"Apagar {num(np_)} emails sem backup ({human(bp)})" if delete else
                 f"Fazer backup de {num(nb)} emails ({human(bb)})" if nb else "Fazer backup")
        if delete and nb and np_:
            label += f" + {num(np_)} sem backup"
        self.go_btn.config(text=label if (nb or np_) else ("Fazer backup e apagar" if delete else "Fazer backup"))
        missing = (
            "Comece pelo passo 1: Analisar Outlook." if not res else
            "Analisando…" if self.running and self.scanning else
            "Aguarde o fim da operação atual." if self.running else
            "Backup indisponível: só a cópia local foi lida. Veja a mensagem no alto da janela." if not res.deletable else
            "A análise foi interrompida. Analise de novo até o fim." if res.cancelled else
            "Passo 2: marque pelo menos uma caixa, ano ou pasta." if not (nb or np_) else
            "Passo 3: escolha onde salvar o backup." if not self.dest_var.get().strip() else "")
        if not missing and not delete and t[PURGE][0]:
            missing = "As pastas ✖ ficam como estão: \"Só fazer backup\" não apaga nada."
        if not missing and delete and not in_cloud(self.dest_var.get()):
            missing = "Atenção: o destino está fora do OneDrive/SharePoint (veja o passo 3)."
        ready = bool(res and res.deletable and not res.cancelled and not self.running
                     and (nb or np_) and self.dest_var.get().strip())
        self.go_btn.config(state="normal" if ready else "disabled")
        self.go_hint.config(text=missing, style="Warn.TLabel" if ready and missing else "Hint.TLabel")
        self.step2.config(text="✓ 2. Pastas marcadas" if nb or np_ else "2. Marque o que vai para o backup")

    # ------------------------------------------------------------- backup

    def choose_dest(self) -> bool:
        """Folder picker. Starts in OneDrive, where the IATec can recover the backup. True if one was chosen."""
        start = self.dest_var.get().strip()
        start = start if os.path.isdir(start) else (cloud_roots() or [None])[0]
        d = filedialog.askdirectory(title="Escolha onde salvar o backup (de preferência no OneDrive da organização)",
                                    initialdir=start, mustexist=True, parent=self)
        if d:
            self.dest_var.set(os.path.normpath(d))
            save_settings(dest=self.dest_var.get())
        return bool(d)

    def update_free(self):
        d = self.dest_var.get().strip()
        probe = d if os.path.isdir(d) else os.path.dirname(d)   # the default folder is created on first use
        try:
            u = shutil.disk_usage(probe)
            self.free_label.config(text=f"{human(u.free)} livres no disco")
        except (OSError, ValueError):
            self.free_label.config(text="escolha uma pasta" if not d else "pasta não encontrada")
        self.rest_hint.config(text=f"Os backups deste PC são salvos em: {d}" if d else "")
        if not d:
            self.dest_info.config(text="Escolha uma pasta no OneDrive da organização.", style="Hint.TLabel")
        elif in_cloud(d):
            self.dest_info.config(style="Ok.TLabel", text=(
                "✓ No OneDrive/SharePoint da organização: o backup fica na nuvem e o IATec consegue resgatá-lo. "
                "O OneDrive precisa terminar de sincronizar antes de você desligar o PC."))
        else:
            self.dest_info.config(style="Warn.TLabel", text=(
                "⚠ Fora do OneDrive/SharePoint: o backup fica só neste disco. Se o disco ou pendrive se perder, "
                "os emails apagados se perdem, e o IATec não consegue resgatá-los."))

    def start_backup(self):
        delete_after = self.mode_var.get() == "delete"
        tot = self.selection_totals()
        (nb, bb), (np_, bp) = tot[BACKUP], tot[PURGE]
        if not delete_after:
            np_ = bp = 0  # "only back up" never deletes, so "só apagar" folders are left alone
        # The destination also holds the run log, so it's needed even when only purging.
        dest = os.path.normpath(self.dest_var.get().strip())
        if not os.path.isdir(dest):
            if os.path.isdir(os.path.dirname(dest)):
                os.makedirs(dest, exist_ok=True)   # e.g. the default folder inside OneDrive
            elif not self.choose_dest():
                return
            dest = os.path.normpath(self.dest_var.get().strip())
        save_settings(dest=dest, domains=self.domains_var.get())
        if delete_after and nb and not in_cloud(dest) and not messagebox.askyesno(
                "Salvar fora do OneDrive?",
                f"{dest}\nnão está no OneDrive/SharePoint da organização.\n\n"
                "Os emails vão ser apagados da caixa e a única cópia vai ficar neste disco. Se ele se perder, "
                "o IATec não consegue resgatar os emails.\n\nContinuar mesmo assim?", icon="warning", default="no"):
            return
        free = shutil.disk_usage(dest).free
        if nb and free < bb * MSG_OVERHEAD and not messagebox.askyesno(
                "Espaço insuficiente?",
                f"O backup precisa de cerca de {human(bb * MSG_OVERHEAD)}, mas {dest} tem {human(free)} livres.\n\n"
                "Começar mesmo assim? O MailSize para sozinho se o disco encher.", icon="warning", default="no"):
            return
        if delete_after:
            lines = []
            if nb:
                lines.append(f"☑ Fazer backup de {num(nb)} emails ({human(bb)}) em:\n{dest}\n"
                             "e apagar cada um da caixa só depois que o .msg dele for verificado.")
            if np_:
                lines.append(f"✖ APAGAR SEM BACKUP {num(np_)} emails ({human(bp)}) das pastas marcadas como "
                             "\"apagar sem backup\". Eles não poderão ser restaurados pelo MailSize.")
            per = self.per_mailbox()
            all_mbx = {n[1] for n in self.rows.values() if n[0] == "mbx"}
            if len(all_mbx) > 1:  # with several mailboxes, spell out what happens to each one
                rows = []
                for mbx, d in per.items():
                    parts = [f"☑ {num(d[BACKUP][0])} com backup" if BACKUP in d else "",
                             f"✖ {num(d[PURGE][0])} sem backup" if PURGE in d else ""]
                    rows.append(f"   {mbx}: " + ", ".join(p for p in parts if p))
                untouched = sorted(all_mbx - set(per))
                rows += [f"   {m}: não será tocada" for m in untouched]
                lines.append("Por caixa de correio:\n" + "\n".join(rows))
            # Someone else's or a shared mailbox (e.g. IT running MailSize with Full Access): make it unmissable.
            others = [m for m in per if self.me and backup.owner_address(m).lower() != self.me.lower()]
            if others:
                lines.append(f"⚠ ATENÇÃO: {'esta caixa não é' if len(others) == 1 else 'estas caixas não são'} "
                             f"a sua ({self.me}):\n" + "\n".join(f"   {m}" for m in others)
                             + "\nConfirme com o dono da caixa antes de apagar.")
            kinds = {self.res.kinds.get(k, "") for (y, k), a in self.actions.items() if a != SKIP}
            if any(c.startswith(("IPF.Appointment", "IPF.Contact", "IPF.Task")) for c in kinds):
                lines.append("⚠ Há pastas de Calendário, Contatos ou Tarefas marcadas. Apagar itens do "
                             "calendário tira os compromissos da agenda, inclusive séries recorrentes criadas "
                             "nesses anos que ainda estejam ativas.")
            if not messagebox.askyesno(
                    "Fazer backup e apagar?",
                    "\n\n".join(lines) + "\n\n"
                    "• Os emails apagados não passam pela lixeira.\n"
                    "• O Exchange guarda os emails em Itens Recuperáveis durante o prazo de retenção "
                    "(14 dias por padrão) e depois os elimina.\n"
                    "• Pastas marcadas ☐ não são tocadas.",
                    icon="warning", default="no"):
                return
            typed = simpledialog.askstring("Confirmar", f"Digite {CONFIRM_WORD} para apagar {num(nb + np_)} emails "
                                           f"({num(np_)} deles sem backup):" if np_ else
                                           f"Digite {CONFIRM_WORD} para fazer backup e apagar {num(nb)} emails:",
                                           parent=self)
            if typed != CONFIRM_WORD:
                return
        elif not messagebox.askyesno("Fazer backup?", f"Fazer backup de {num(nb)} emails ({human(bb)}) em:\n{dest}\n\n"
                                     "Nada será apagado da caixa."):
            return
        self.run_backup(dest, dict(self.actions), delete_after)

    def run_backup(self, dest: str, actions: dict, delete_after: bool):
        job = backup.build_job(self.res.targets, actions)
        self.last_dest = dest
        internal = parse_domains(self.domains_var.get())
        workers = self.workers()
        save_settings(workers=workers)

        def work():
            try:
                st = backup.run(job, dest, delete_after, lambda s: self.q.put(("backup_progress", s)), self.cancel,
                                internal, self.me, workers, checks=self.res.checks)
                self.q.put(("backed_up", st, delete_after))
            except Exception as e:
                self.q.put(("error", e))

        self.prog = ProgressWindow(self, "Fazendo backup e apagando" if delete_after else "Fazendo backup")
        self.start(work)

    def show_stats(self, st: backup.Stats):
        self.last = st
        if not self.prog:
            return
        self.prog.show(st.phase, st.folder, st.bytes_done, st.bytes_total, self.rate_line(st), self.time_line(st),
                         f"Salvos {num(st.saved)}  ·  Já no backup {num(st.already)}  ·  "
                         f"Apagados {num(st.deleted)}  ·  Apagados sem backup {num(st.purged)}  ·  "
                         f"Erros {num(st.errors)}", f"Último erro: {st.last_error}" if st.last_error else "")

    @staticmethod
    def rate_line(st) -> str:
        rate = st.bytes_done / st.elapsed if st.elapsed > 0 else 0
        return (f"{num(st.done)} / {num(st.total)} emails  ·  {human(st.bytes_done)} / "
                f"{human(st.bytes_total)}  ·  {human(rate)}/s")

    @staticmethod
    def time_line(st) -> str:
        eta = st.eta
        return f"Decorrido {hms(st.elapsed)}  ·  " + (
            f"faltam cerca de {hms(eta)}" if eta is not None else "calculando o tempo restante…")

    def after_backup(self, st: backup.Stats, delete_after: bool):
        self.running = False
        self.update_free()  # the run may have created the destination folder
        self.show_stats(st)
        if self.auto:
            import json
            with open(self.auto[2], "w", encoding="utf-8") as f:
                json.dump({k: v for k, v in vars(st).items() if k != "started"}
                          | {"seconds": round(st.elapsed, 1)}, f, ensure_ascii=False, indent=1)
            self.auto = None  # one run only; the window stays for the user
        head = f"Interrompido: {st.stopped}." if st.stopped else "Concluído."
        body = (f"{head}\n\nSalvos {num(st.saved)} emails"
                + (f" ({num(st.already)} já estavam neste backup)" if st.already else "") + "."
                + (f"\nApagados {num(st.deleted)} da caixa de correio, depois do backup." if delete_after else "")
                + (f"\nApagados {num(st.purged)} sem backup." if st.purged else "")
                + (f"\n{num(st.errors)} erro(s): veja no log quais emails e por quê."
                   + ("\nOs emails cujo backup falhou NÃO foram apagados." if delete_after else "")
                   if st.errors else "")
                + f"\n\nO backup está em:\n{self.last_dest}")
        if self.prog:
            self.prog.finish(head, f"Levou {hms(st.elapsed)}", index=st.index_path, folder=self.last_dest,
                             log=st.log_path)
        self.refresh_buttons()
        (messagebox.showwarning if st.errors or st.stopped else messagebox.showinfo)(
            "MailSize", body, parent=self.prog or self)
        if delete_after and (st.deleted or st.purged):
            self.toggle_scan()  # totals and entry IDs are stale now

    # ------------------------------------------------------------ restore

    def start_restore(self):
        from mailsize.restore_dialog import RestoreDialog

        d = filedialog.askdirectory(title="Escolha a pasta do backup (a que tem index.html, ou a pasta acima dela)",
                                    initialdir=self.dest_var.get() if os.path.isdir(self.dest_var.get()) else None,
                                    mustexist=True, parent=self)
        if not d:
            return
        roots = restore.find_roots(os.path.normpath(d))
        if not roots:
            messagebox.showerror("MailSize", "Esta pasta não tem um backup do MailSize.\n\n"
                                 "Escolha a pasta da caixa (a que tem index.html e as pastas dos anos) ou a pasta acima dela.")
            return
        dlg = RestoreDialog(self, roots, num, human)
        self.wait_window(dlg)
        if not dlg.result:
            return
        selection, separate = dlg.result
        n = sum(v[0] for k, v in dlg.items.items() if k[2] in selection.get(k[0], ()))
        b = sum(v[1] for k, v in dlg.items.items() if k[2] in selection.get(k[0], ()))
        where = (f"na pasta \"{restore.SEPARATE_FOLDER}\" de cada caixa" if separate
                 else "nas pastas de onde saíram (recriadas se não existirem mais)")
        if not messagebox.askyesno("Restaurar emails?",
                                   f"Restaurar {num(n)} emails ({human(b)}) {where}?\n\n"
                                   "• Eles voltam a ocupar espaço na caixa de correio.\n"
                                   "• Os arquivos do backup não são alterados.\n"
                                   "• Rodar de novo não duplica: o índice marca o que já foi restaurado."):
            return
        workers = self.workers()
        self.last_dest = os.path.dirname(roots[0])

        def work():
            try:
                st = restore.run(selection, lambda s: self.q.put(("restore_progress", s)), self.cancel,
                                 workers, separate)
                self.q.put(("restored", st))
            except Exception as e:
                self.q.put(("error", e))

        self.prog = ProgressWindow(self, "Restaurando")
        self.start(work)

    def show_restore_stats(self, st: restore.Stats):
        if self.prog:
            self.prog.show(st.phase, st.folder, st.bytes_done, st.bytes_total, self.rate_line(st),
                             self.time_line(st), f"Restaurados {num(st.restored)}  ·  Erros {num(st.errors)}",
                             f"Último erro: {st.last_error}" if st.last_error else "")

    def after_restore(self, st: restore.Stats):
        self.running = False
        self.show_restore_stats(st)
        head = f"Interrompido: {st.stopped}." if st.stopped else "Concluído."
        if self.prog:
            self.prog.finish(head, f"Levou {hms(st.elapsed)}", folder=self.last_dest, log=st.log_path)
        self.refresh_buttons()
        (messagebox.showwarning if st.errors or st.stopped else messagebox.showinfo)(
            "MailSize", f"{head}\n\nRestaurados {num(st.restored)} emails."
            + (f"\n{num(st.errors)} erro(s): veja no log quais emails e por quê." if st.errors else ""),
            parent=self.prog or self)


class ProgressWindow(tk.Toplevel):
    """Backup/restore progress in its own window, so the main window only shows the steps.

    Modal while the job runs (nothing in the main window may change under it); closing it then
    means "Parar". When the job ends it shows where the results are.
    """

    def __init__(self, app: App, title: str):
        super().__init__(app)
        self.app = app
        self.title(f"MailSize: {title}")
        self.geometry("640x330")
        self.transient(app)
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        box = ttk.Frame(self, padding=14)
        box.pack(fill="both", expand=True)
        self.phase = ttk.Label(box, text=title, font=("Segoe UI", 11, "bold"))
        self.phase.pack(anchor="w")
        self.where = ttk.Label(box, text="", style="Hint.TLabel", wraplength=600)
        self.where.pack(anchor="w")
        self.bar = ttk.Progressbar(box, mode="determinate")
        self.bar.pack(fill="x", pady=8)
        self.counts = ttk.Label(box, text="")
        self.counts.pack(anchor="w")
        self.times = ttk.Label(box, text="")
        self.times.pack(anchor="w")
        self.outcome = ttk.Label(box, text="")
        self.outcome.pack(anchor="w", pady=(4, 0))
        self.err = ttk.Label(box, text="", foreground="#b00020", wraplength=600)
        self.err.pack(anchor="w")
        self.btns = ttk.Frame(box)
        self.btns.pack(side="bottom", fill="x", pady=(10, 0))
        self.stop_btn = ttk.Button(self.btns, text="Parar", command=app.stop)
        self.stop_btn.pack(side="right")
        ttk.Label(self.btns, style="Hint.TLabel", text="Parar termina o email atual; o que já foi salvo continua valendo."
                  ).pack(side="left")

    def show(self, phase, where, done, total, counts, times, outcome, err):
        self.phase.config(text=phase)
        self.where.config(text=where)
        self.bar.config(maximum=max(total, 1), value=done)
        self.counts.config(text=counts)
        self.times.config(text=times)
        self.outcome.config(text=outcome)
        self.err.config(text=err)

    def stopping(self):
        self.stop_btn.config(state="disabled")
        self.phase.config(text="Parando depois do email atual…")

    def finish(self, head: str, times: str, index: str = "", folder: str = "", log: str = ""):
        """Swap Parar for the result buttons; the window stays until the person closes it."""
        self.grab_release()
        self.phase.config(text=head)
        if times:
            self.times.config(text=times)
        for w in self.btns.winfo_children():
            w.destroy()
        ttk.Button(self.btns, text="Fechar", command=self.destroy).pack(side="right")
        for text, path in (("Abrir log (CSV)", log), ("Abrir pasta do backup", folder),
                           ("Abrir índice (pesquisa)", index)):
            if path:
                ttk.Button(self.btns, text=text, command=lambda p=path: os.startfile(p)).pack(side="left", padx=(0, 8))

    def on_close(self):
        if self.app.running:
            if messagebox.askyesno("Parar?", "Parar depois do email atual?", parent=self):
                self.app.stop()
            return
        self.destroy()

    def destroy(self):
        if self.app.prog is self:
            self.app.prog = None
        super().destroy()


SETTINGS = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "MailSize", "settings.json")


def load_settings() -> dict:
    import json

    try:
        with open(SETTINGS, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_settings(**values):
    import json

    try:
        os.makedirs(os.path.dirname(SETTINGS), exist_ok=True)
        with open(SETTINGS, "w", encoding="utf-8") as f:
            json.dump(load_settings() | values, f, ensure_ascii=False, indent=1)
    except OSError:
        pass  # settings are a convenience; never block a backup on them


@functools.lru_cache(maxsize=1)   # registry read once: refresh_buttons asks on every click
def cloud_roots() -> tuple[str, ...]:
    """Folders the OneDrive client syncs to the organization's OneDrive/SharePoint, where the IATec
    (the tenant's admin) can recover a backup. OneDrive for Business first, then synced SharePoint
    libraries. Consumer OneDrive ("personal") is left out: it isn't the organization's.
    """
    roots = [os.environ["OneDriveCommercial"]] if os.environ.get("OneDriveCommercial") else []
    try:
        import winreg

        base = r"Software\SyncEngines\Providers\OneDrive"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, base) as k:
            for i in range(winreg.QueryInfoKey(k)[0]):
                with winreg.OpenKey(k, winreg.EnumKey(k, i)) as sub:
                    vals = {winreg.EnumValue(sub, j)[0]: winreg.EnumValue(sub, j)[1]
                            for j in range(winreg.QueryInfoKey(sub)[1])}
                if vals.get("MountPoint") and str(vals.get("LibraryType", "")).lower() != "personal":
                    roots.append(vals["MountPoint"])
    except (ImportError, OSError):
        pass  # not Windows, or OneDrive never set up
    out: list[str] = []
    for r in roots:
        r = os.path.normcase(os.path.normpath(r))
        if r not in out:
            out.append(r)
    return tuple(out)


def in_cloud(path: str) -> bool:
    """Is `path` inside a folder synced to the organization's OneDrive/SharePoint?"""
    p = os.path.normcase(os.path.normpath(path.strip())) if path.strip() else ""
    return bool(p) and any(p == r or p.startswith(r.rstrip(os.sep) + os.sep) for r in cloud_roots())


def default_dest() -> str:
    """First-run destination: a folder in OneDrive for Business, or empty when there is none."""
    od = os.environ.get("OneDriveCommercial")
    return os.path.join(od, BACKUP_FOLDER) if od else ""


def mailbox_of(key) -> str:
    """Mailbox (store) name of a folder key: its path's first segment."""
    return key[2].partition("/")[0]


def mailbox_owner(res: ScanResult) -> str:
    """The signed-in person's SMTP: the profile's default store, else the first store name that carries one."""
    return backup.owner_address(res.primary) or next(
        (a for src in res.sources if (a := backup.owner_address(src))), "")


def backup_domain(addr: str) -> str:
    return addr.rpartition("@")[2].lower()


def parse_domains(text: str) -> set[str]:
    return {d.strip().lower().lstrip("@") for d in text.replace(";", ",").split(",") if d.strip()}


# ------------------------------------------------------------------------ CLI

def cli_scan(out_path: str) -> int:
    """`MailSize.exe --cli out.json`: headless scan, for scheduled/remote runs."""
    import json
    import time

    t0 = time.time()
    try:
        res = scan(lambda *_: None, threading.Event())
        data = {"years": {str(y): vars(v) for y, v in sorted(res.years.items())},
                "total": vars(res.total), "sources": res.sources, "skipped": res.skipped,
                "deletable": res.deletable,
                "targets": {str(y): sum(map(len, f.values())) for y, f in sorted(res.targets.items())},
                "folders": [{"year": y, "path": k[2], "kind": res.kinds.get(k, ""), "locked": res.locked.get(k, ""),
                             "count": len(m), "bytes": sum(s for _, s in m)}
                            for y, f in sorted(res.targets.items()) for k, m in sorted(f.items(), key=lambda i: i[0][2])]}
    except Exception as e:
        data = {"error": repr(e)}
    data["seconds"] = round(time.time() - t0, 1)
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    return 1 if "error" in data else 0


def cli_backup(dest: str, years: str, out_path: str) -> int:
    """`MailSize.exe --backup DEST 2024[,2025] out.json`: headless backup only. Never deletes."""
    import json

    try:
        res = scan(lambda *_: None, threading.Event())
        chosen = {int(y) for y in years.split(",")}
        job = backup.build_job(res.targets, {(y, k): backup.BACKUP for y in chosen for k in res.targets.get(y, {})})
        me = mailbox_owner(res)
        st = backup.run(job, dest, False, lambda s: None, threading.Event(), parse_domains(backup_domain(me)), me,
                        checks=res.checks)
        data = {k: v for k, v in vars(st).items() if k != "started"} | {"seconds": round(st.elapsed, 1)}
    except Exception as e:
        data = {"error": repr(e)}
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    return 1 if "error" in data else 0


def cli_restore(path: str, folders: str, out_path: str) -> int:
    """`MailSize.exe --restore BACKUP "Pasta|Pasta/Sub" out.json` ("*" = every folder): headless restore.

    MAILSIZE_RESTORE_SEPARATE=1 restores under SEPARATE_FOLDER; MAILSIZE_RESTORE_LIMIT=n stops after n (tests).
    """
    import json

    try:
        roots = restore.find_roots(os.path.normpath(path))
        if not roots:
            raise RuntimeError(f"nenhum backup do MailSize em {path}")
        wanted = None if folders == "*" else set(folders.split("|"))
        sel = {r: {k[2] for k in restore.summary([r]) if wanted is None or k[2] in wanted} for r in roots}
        st = restore.run(sel, lambda s: None, threading.Event(),
                         separate=os.environ.get("MAILSIZE_RESTORE_SEPARATE") == "1",
                         limit=int(os.environ.get("MAILSIZE_RESTORE_LIMIT") or 0))
        data = {k: v for k, v in vars(st).items() if k != "started"} | {"seconds": round(st.elapsed, 1)}
    except Exception as e:
        data = {"error": repr(e)}
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    return 1 if "error" in data else 0


def main() -> int:
    import sys

    a = sys.argv[1:]
    if len(a) == 2 and a[0] == "--cli":
        return cli_scan(a[1])
    if len(a) == 4 and a[0] == "--backup":
        return cli_backup(a[1], a[2], a[3])
    if len(a) == 4 and a[0] == "--restore":
        return cli_restore(a[1], a[2], a[3])
    if len(a) == 4 and a[0] == "--auto-backup":  # same as --backup, but in the visible window
        app = App(auto=(a[1], [int(y) for y in a[2].split(",")], a[3]))
        if os.environ.get("MAILSIZE_WORKERS"):     # remote speed tests
            app.workers_var.set(int(os.environ["MAILSIZE_WORKERS"]))
        app.mainloop()
        return 0
    App().mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
