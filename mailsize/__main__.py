"""MailSize GUI: scan Outlook, show count/size per year, back up selected years
to .msg files and optionally delete them from the mailbox after each backup is verified.
"Restaurar…" puts deleted emails back from such a backup (restore.py).

Tkinter (stdlib) keeps the .exe small. Scan and backup run on worker threads
and report through a queue that the Tk loop drains every 100 ms (Tk is not thread-safe).
"""
from __future__ import annotations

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
MARK = {BACKUP: "☑ backup", PURGE: "✖ só apagar", SKIP: "☐ ignorar"}
CYCLE = {SKIP: BACKUP, BACKUP: PURGE, PURGE: SKIP}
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
    def __init__(self, auto: tuple[str, list[int], str] | None = None):
        """auto = (dest, years, result_json): scan, select, back up (never delete) on screen, unattended.
        Used for visible remote test runs."""
        super().__init__()
        self.auto = auto
        self.title("MailSize: emails do Outlook por ano")
        self.geometry("880x780")
        self.minsize(600, 480)
        self.q: queue.Queue = queue.Queue()
        self.cancel = threading.Event()
        self.running = False  # not thread.is_alive(): the worker is still alive when its result arrives
        self.res: ScanResult | None = None
        self.actions: dict[tuple, str] = {}   # (year, folder key) -> BACKUP / PURGE / SKIP
        self.rows: dict[str, tuple] = {}      # tree iid -> node: ("mbx", name) / ("year", name, y) / (y, folder key)
        self.last: backup.Stats | None = None

        top = ttk.Frame(self, padding=10)
        top.pack(fill="x")
        self.scan_btn = ttk.Button(top, text="Analisar Outlook", command=self.toggle_scan)
        self.scan_btn.pack(side="left")
        self.bak_btn = ttk.Button(top, text="Backup…", command=lambda: self.start_backup(False))
        self.bak_btn.pack(side="left", padx=(8, 0))
        self.del_btn = ttk.Button(top, text="Backup e apagar…", command=lambda: self.start_backup(True))
        self.del_btn.pack(side="left", padx=(8, 0))
        self.stop_btn = ttk.Button(top, text="Parar", command=self.stop, state="disabled")
        self.stop_btn.pack(side="right")
        # Works without a scan: it only needs a backup folder and the Outlook profile.
        self.res_btn = ttk.Button(top, text="Restaurar…", command=self.start_restore)
        self.res_btn.pack(side="right", padx=(0, 8))

        style = ttk.Style(self)
        style.configure("Treeview", rowheight=26, font=("Segoe UI", 10))
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))
        cols = ("act", "count", "size", "share")
        self.tree = ttk.Treeview(self, columns=cols, show="tree headings", selectmode="none", height=12)
        self.tree.heading("#0", text="Caixa / Ano / Pasta")
        self.tree.column("#0", width=300, stretch=True)
        for c, label, w, anchor in (("act", "Ação", 120, "w"), ("count", "Emails", 90, "e"),
                                    ("size", "Tamanho", 110, "e"), ("share", "% do total", 80, "e")):
            self.tree.heading(c, text=label)
            self.tree.column(c, width=w, anchor=anchor, stretch=False)
        # Zebra rows for folders, a tinted bold band per year, gray for read-only folders.
        self.tree.tag_configure("mailbox", background="#c3d6ee", font=("Segoe UI", 10, "bold"))
        self.tree.tag_configure("year", background="#e3edf8", font=("Segoe UI", 10, "bold"))
        self.tree.tag_configure("odd", background="#ffffff")
        self.tree.tag_configure("even", background="#f2f4f7")
        self.tree.tag_configure("locked", foreground="#8a8a8a")
        self.tree.tag_configure("total", background="#e4e4e4", font=("Segoe UI", 10, "bold"))
        scroll = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.bind("<Button-1>", self.on_click)
        self.tree.bind("<Button-3>", self.on_right_click)
        tree_box = ttk.Frame(self)
        tree_box.pack(fill="both", expand=True, padx=10)
        self.tree.pack(in_=tree_box, side="left", fill="both", expand=True)
        scroll.pack(in_=tree_box, side="right", fill="y")
        # tree_box was created after the tree and scrollbar, so Tk stacks it on top and hides them: raise them.
        self.tree.lift(tree_box)
        scroll.lift(tree_box)

        self.sel_label = ttk.Label(self, text="O Outlook precisa estar instalado e conectado. Clique em Analisar Outlook.",
                                   padding=(10, 4))
        self.sel_label.pack(fill="x")

        # Settings rows. Both values persist in %APPDATA%\MailSize\settings.json.
        cfg = load_settings()
        opts = ttk.Frame(self, padding=(10, 0, 10, 6))
        opts.pack(fill="x")
        opts.columnconfigure(1, weight=1)
        ttk.Label(opts, text="Salvar backup em:").grid(row=0, column=0, sticky="w")
        self.dest_var = tk.StringVar(value=cfg.get("dest", ""))
        ttk.Entry(opts, textvariable=self.dest_var).grid(row=0, column=1, sticky="ew", padx=6)
        ttk.Button(opts, text="Escolher…", command=self.choose_dest).grid(row=0, column=2)
        self.free_label = ttk.Label(opts, text="", foreground="#555", width=26)
        self.free_label.grid(row=0, column=3, sticky="w", padx=(8, 0))
        # Category rules: senders/recipients in these domains count as Internal (subdomains included).
        ttk.Label(opts, text="Domínios internos:").grid(row=1, column=0, sticky="w", pady=(4, 0))
        self.domains_var = tk.StringVar(value=cfg.get("domains", ""))
        ttk.Entry(opts, textvariable=self.domains_var).grid(row=1, column=1, sticky="ew", padx=6, pady=(4, 0))
        ttk.Label(opts, text="separados por vírgula", foreground="#777").grid(row=1, column=2, columnspan=2, sticky="w", pady=(4, 0))
        ttk.Label(opts, text="Cópias em paralelo:").grid(row=2, column=0, sticky="w", pady=(4, 0))
        self.workers_var = tk.IntVar(value=int(cfg.get("workers", backup.WORKERS)))
        ttk.Spinbox(opts, from_=1, to=12, width=5, textvariable=self.workers_var).grid(
            row=2, column=1, sticky="w", padx=6, pady=(4, 0))
        ttk.Label(opts, text="mais = mais rápido, até o limite da rede e do Exchange (padrão 8)",
                  foreground="#777").grid(row=2, column=2, columnspan=2, sticky="w", pady=(4, 0))
        self.dest_var.trace_add("write", lambda *_: self.update_free())
        self.update_free()
        self.me = ""

        # Progress panel: phase, bar, counts, time, outcome.
        box = ttk.LabelFrame(self, text="Progresso", padding=10)
        box.pack(fill="x", padx=10, pady=(0, 10))
        self.phase = ttk.Label(box, text="Aguardando", font=("Segoe UI", 9, "bold"))
        self.phase.pack(anchor="w")
        self.where = ttk.Label(box, text="", foreground="#555")
        self.where.pack(anchor="w")
        self.bar = ttk.Progressbar(box, mode="determinate")
        self.bar.pack(fill="x", pady=6)
        self.counts = ttk.Label(box, text="")
        self.counts.pack(anchor="w")
        self.times = ttk.Label(box, text="")
        self.times.pack(anchor="w")
        self.outcome = ttk.Label(box, text="")
        self.outcome.pack(anchor="w")
        self.err = ttk.Label(box, text="", foreground="#b00020", wraplength=700)
        self.err.pack(anchor="w")
        links = ttk.Frame(box)
        links.pack(anchor="w", pady=(6, 0))
        self.open_index_btn = ttk.Button(links, text="Abrir índice (pesquisa)", state="disabled",
                                         command=lambda: os.startfile(self.last.index_path))
        self.open_index_btn.pack(side="left", padx=(0, 8))
        self.open_dir_btn = ttk.Button(links, text="Abrir pasta do backup", state="disabled",
                                       command=lambda: os.startfile(self.last_dest))
        self.open_dir_btn.pack(side="left")
        self.open_log_btn = ttk.Button(links, text="Abrir log (CSV)", state="disabled",
                                       command=lambda: os.startfile(self.last.log_path))
        self.open_log_btn.pack(side="left", padx=(8, 0))
        self.last_dest = ""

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

    # ------------------------------------------------------------- workers

    def start(self, target, phase: str):
        self.cancel.clear()
        self.running = True
        self.bar.config(value=0)
        self.phase.config(text=phase)
        for w in (self.where, self.counts, self.times, self.outcome, self.err):
            w.config(text="")
        self.refresh_buttons()
        threading.Thread(target=target, daemon=True).start()

    def stop(self):
        self.cancel.set()
        self.stop_btn.config(state="disabled")
        self.phase.config(text="Parando depois do email atual…")

    def toggle_scan(self):
        if not self.running:
            self.start(self.run_scan, "Analisando")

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
                    self.running = False
                    self.phase.config(text="Erro")
                    self.err.config(text=str(msg[1]))
                    self.refresh_buttons()
                    from mailsize.environment import check
                    env = check()
                    if env.needs_guidance and not self.auto:
                        self.show_guide(env)
                    else:
                        messagebox.showerror("MailSize", f"Erro do Outlook:\n{msg[1]}")
        except queue.Empty:
            pass
        if m := latest.get("scan_progress"):
            _, d, t, p = m
            self.bar.config(maximum=max(t, 1), value=d)
            self.where.config(text=p)
            self.counts.config(text=f"{num(d)} / {num(t)} emails listados")
        if m := latest.get("backup_progress"):
            self.show_stats(m[1])
        if m := latest.get("restore_progress"):
            self.show_restore_stats(m[1])
        self.after(100, self.poll)

    # ------------------------------------------------------------ results

    def show(self, res: ScanResult):
        self.running = False
        self.res = res
        self.actions.clear()
        self.rows.clear()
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
                             values=(MARK[SKIP], num(m_count), human(m_bytes), pct(m_bytes)))
            self.rows[m_iid] = ("mbx", mbx)
            for y in sorted(years, reverse=True):
                y_iid = f"{m_iid}|{y}"
                y_count = sum(len(res.targets[y][k]) for k in years[y])
                y_bytes = sum(s for k in years[y] for _, s in res.targets[y][k])
                self.tree.insert(m_iid, "end", iid=y_iid, text=str(y), open=True, tags=("year",),
                                 values=(MARK[SKIP], num(y_count), human(y_bytes), pct(y_bytes)))
                self.rows[y_iid] = ("year", mbx, y)
                for i, key in enumerate(sorted(years[y], key=lambda k: k[2].lower())):
                    msgs = res.targets[y][key]
                    size = sum(s for _, s in msgs)
                    lock = res.locked.get(key)
                    iid = f"{y_iid}|{i}"
                    tags = ("odd" if i % 2 else "even",) + (("locked",) if lock else ())
                    self.tree.insert(y_iid, "end", iid=iid, text=key[2].partition("/")[2], tags=tags,
                                     values=(f"— {lock}" if lock else MARK[SKIP], num(len(msgs)), human(size),
                                             pct(size)))
                    if lock:
                        continue  # shown so nothing is hidden, but never backed up or deleted
                    self.rows[iid] = (y, key)
                    self.actions[(y, key)] = SKIP
        self.tree.insert("", "end", iid="total", text="Total", tags=("total",),
                         values=("", num(total.count), human(total.bytes), "100%"))
        self.repaint()
        self.phase.config(text="Análise interrompida: totais parciais" if res.cancelled else "Análise concluída")
        self.where.config(text="Lido de: " + "; ".join(res.sources) if res.sources else "")
        if self.me and not self.domains_var.get().strip():
            self.domains_var.set(backup_domain(self.me))
        self.bar.config(value=self.bar.cget("maximum"))
        if res.skipped:
            self.err.config(text=f"{len(res.skipped)} pasta(s) ignorada(s): " + " | ".join(res.skipped[:5]))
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
        """Folders show their action; mailbox and year rows show the shared one, ◐ when mixed."""
        for iid, node in self.rows.items():
            acts = {self.actions[k] for k in self.members(node)}
            if not acts:
                text = "— só leitura"
            elif len(acts) == 1:
                text = MARK[acts.pop()]
            else:
                text = "◐ misto"
            self.tree.set(iid, "act", text)
        for iid in self.tree.get_children():  # mailboxes whose folders are all locked
            if iid not in self.rows and iid != "total":
                self.tree.set(iid, "act", "— só leitura")

    # Click cycles ☐ › ☑ › ✖ for a folder, or for every folder under a year or mailbox (◐ starts over at ☑).
    def on_click(self, event):
        row = self.tree.identify_row(event.y)
        if not row or row not in self.rows or self.running or not self.res:
            return
        if "indicator" in self.tree.identify_element(event.x, event.y):
            return  # the ▸/▾ arrow only expands/collapses
        node = self.rows[row]
        acts = {self.actions[k] for k in self.members(node)}
        if acts:
            self.set_node(node, CYCLE[acts.pop()] if len(acts) == 1 else BACKUP)
        self.refresh_buttons()
        return "break"  # keep Treeview from toggling the row open/closed on a plain click

    def on_right_click(self, event):
        """Menu to pick an action directly for a mailbox, a year or one folder."""
        row = self.tree.identify_row(event.y)
        if not row or row not in self.rows or self.running or not self.res:
            return
        node = self.rows[row]
        scope = {"mbx": " (todas as pastas desta caixa)", "year": " (todas as pastas do ano nesta caixa)"}
        menu = tk.Menu(self, tearoff=False)
        for act in (BACKUP, PURGE, SKIP):
            menu.add_command(label=MARK[act] + scope.get(node[0], ""),
                             command=lambda a=act: (self.set_node(node, a), self.refresh_buttons()))
        menu.tk_popup(event.x_root, event.y_root)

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
        for (y, key), act in self.actions.items():
            if act in out:
                msgs = self.res.targets[y][key]
                out[act][0] += len(msgs)
                out[act][1] += sum(s for _, s in msgs)
        return {k: tuple(v) for k, v in out.items()}

    def refresh_buttons(self):
        res = self.res
        self.scan_btn.config(state="disabled" if self.running else "normal")
        self.stop_btn.config(state="normal" if self.running else "disabled")
        self.res_btn.config(state="disabled" if self.running else "normal")
        # Backup needs the server (MAPI) scan and a complete one: a partial scan would back up partially.
        usable = bool(res and res.deletable and not res.cancelled and not self.running)
        tot = self.selection_totals() if res else {BACKUP: (0, 0), PURGE: (0, 0)}
        self.bak_btn.config(state="normal" if usable and tot[BACKUP][0] else "disabled")
        self.del_btn.config(state="normal" if usable and (tot[BACKUP][0] or tot[PURGE][0]) else "disabled")
        if not res or self.running:
            return
        if not res.deletable:
            self.sel_label.config(text="Backup indisponível: só a cópia local foi lida.")
            return
        if res.cancelled:
            self.sel_label.config(text="Analise de novo até o fim para fazer backup.")
            return
        (nb, bb), (np_, bp) = tot[BACKUP], tot[PURGE]
        if not nb and not np_:
            self.sel_label.config(text="Clique numa caixa, num ano ou numa pasta para trocar a ação (☑ backup › "
                                       "✖ só apagar › ☐ ignorar). Clique direito escolhe direto.")
            return
        text = f"☑ Backup: {num(nb)} emails · {human(bb)}"
        if np_:
            text += f"     ✖ Só apagar (sem backup): {num(np_)} emails · {human(bp)}"
        self.sel_label.config(text=text)

    # ------------------------------------------------------------- backup

    def choose_dest(self) -> bool:
        """Folder picker: any drive, USB disk or network share. Returns True if one was chosen."""
        d = filedialog.askdirectory(title="Escolha onde salvar o backup (qualquer disco ou pasta de rede)",
                                    initialdir=self.dest_var.get() or None, mustexist=True, parent=self)
        if d:
            self.dest_var.set(os.path.normpath(d))
            save_settings(dest=self.dest_var.get(), domains=self.domains_var.get())
        return bool(d)

    def update_free(self):
        d = self.dest_var.get().strip()
        try:
            u = shutil.disk_usage(d)
            self.free_label.config(text=f"{human(u.free)} livres de {human(u.total)}")
        except OSError:
            self.free_label.config(text="escolha uma pasta" if not d else "pasta não encontrada")

    def start_backup(self, delete_after: bool):
        tot = self.selection_totals()
        (nb, bb), (np_, bp) = tot[BACKUP], tot[PURGE]
        if not delete_after:
            np_ = bp = 0  # "Backup…" never deletes, so "só apagar" folders are left alone
        # The destination also holds the run log, so it's needed even when only purging.
        if not os.path.isdir(self.dest_var.get().strip()) and not self.choose_dest():
            return
        dest = os.path.normpath(self.dest_var.get().strip())
        save_settings(dest=dest, domains=self.domains_var.get())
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
                             "\"só apagar\". Eles não poderão ser restaurados pelo MailSize.")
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
                    "• Pastas marcadas ☐ ignorar não são tocadas.",
                    icon="warning", default="no"):
                return
            typed = simpledialog.askstring("Confirmar", f"Digite {CONFIRM_WORD} para apagar {num(nb + np_)} emails "
                                           f"({num(np_)} deles sem backup):" if np_ else
                                           f"Digite {CONFIRM_WORD} para fazer backup e apagar {num(nb)} emails:",
                                           parent=self)
            if typed != CONFIRM_WORD:
                self.phase.config(text="Cancelado")
                return
        elif not messagebox.askyesno("Fazer backup?", f"Fazer backup de {num(nb)} emails ({human(bb)}) em:\n{dest}\n\n"
                                     "Nada será apagado."):
            return
        self.run_backup(dest, dict(self.actions), delete_after)

    def run_backup(self, dest: str, actions: dict, delete_after: bool):
        job = backup.build_job(self.res.targets, actions)
        self.last_dest = dest
        for btn in (self.open_index_btn, self.open_dir_btn, self.open_log_btn):
            btn.config(state="disabled")

        internal = parse_domains(self.domains_var.get())
        try:
            workers = max(1, min(int(self.workers_var.get()), 12))
        except (tk.TclError, ValueError):
            workers = backup.WORKERS
        save_settings(workers=workers)

        def work():
            try:
                st = backup.run(job, dest, delete_after, lambda s: self.q.put(("backup_progress", s)), self.cancel,
                                internal, self.me, workers, checks=self.res.checks)
                self.q.put(("backed_up", st, delete_after))
            except Exception as e:
                self.q.put(("error", e))

        self.start(work, "Fazendo backup e apagando" if delete_after else "Fazendo backup")

    def show_stats(self, st: backup.Stats):
        self.last = st
        self.phase.config(text=st.phase)
        self.where.config(text=st.folder)
        self.bar.config(maximum=max(st.bytes_total, 1), value=st.bytes_done)
        rate = st.bytes_done / st.elapsed if st.elapsed > 0 else 0
        self.counts.config(text=f"{num(st.done)} / {num(st.total)} emails  ·  {human(st.bytes_done)} / "
                                f"{human(st.bytes_total)}  ·  {human(rate)}/s")
        eta = st.eta
        self.times.config(text=f"Decorrido {hms(st.elapsed)}  ·  "
                               + (f"faltam cerca de {hms(eta)}" if eta is not None else "calculando o tempo restante…"))
        self.outcome.config(text=f"Salvos {num(st.saved)}  ·  Já no backup {num(st.already)}  ·  "
                                 f"Apagados {num(st.deleted)}  ·  Apagados sem backup {num(st.purged)}  ·  "
                                 f"Erros {num(st.errors)}")
        self.err.config(text=f"Último erro: {st.last_error}" if st.last_error else "")

    def after_backup(self, st: backup.Stats, delete_after: bool):
        self.running = False
        self.update_free()  # the run may have created the destination folder
        self.show_stats(st)
        self.times.config(text=f"Levou {hms(st.elapsed)}")
        self.open_dir_btn.config(state="normal")
        self.open_log_btn.config(state="normal")
        self.open_index_btn.config(state="normal" if st.index_path else "disabled")  # purge-only runs have none
        self.refresh_buttons()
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
                   if st.errors else ""))
        (messagebox.showwarning if st.errors or st.stopped else messagebox.showinfo)("MailSize", body)
        if delete_after and (st.deleted or st.purged):
            self.start(self.run_scan, "Analisando de novo")  # totals and entry IDs are stale now

    # ------------------------------------------------------------ restore

    def start_restore(self):
        from mailsize.restore_dialog import RestoreDialog

        d = filedialog.askdirectory(title="Escolha a pasta do backup (a que tem index.html, ou a pasta acima dela)",
                                    initialdir=self.dest_var.get() or None, mustexist=True, parent=self)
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
        try:
            workers = max(1, min(int(self.workers_var.get()), 12))
        except (tk.TclError, ValueError):
            workers = restore.WORKERS
        self.last_dest = os.path.dirname(roots[0])
        for btn in (self.open_index_btn, self.open_dir_btn, self.open_log_btn):
            btn.config(state="disabled")

        def work():
            try:
                st = restore.run(selection, lambda s: self.q.put(("restore_progress", s)), self.cancel,
                                 workers, separate)
                self.q.put(("restored", st))
            except Exception as e:
                self.q.put(("error", e))

        self.start(work, "Restaurando")

    def show_restore_stats(self, st: restore.Stats):
        self.phase.config(text=st.phase)
        self.where.config(text=st.folder)
        self.bar.config(maximum=max(st.bytes_total, 1), value=st.bytes_done)
        rate = st.bytes_done / st.elapsed if st.elapsed > 0 else 0
        self.counts.config(text=f"{num(st.done)} / {num(st.total)} emails  ·  {human(st.bytes_done)} / "
                                f"{human(st.bytes_total)}  ·  {human(rate)}/s")
        eta = st.eta
        self.times.config(text=f"Decorrido {hms(st.elapsed)}  ·  "
                               + (f"faltam cerca de {hms(eta)}" if eta is not None else "calculando o tempo restante…"))
        self.outcome.config(text=f"Restaurados {num(st.restored)}  ·  Erros {num(st.errors)}")
        self.err.config(text=f"Último erro: {st.last_error}" if st.last_error else "")

    def after_restore(self, st: restore.Stats):
        self.running = False
        self.show_restore_stats(st)
        self.times.config(text=f"Levou {hms(st.elapsed)}")
        self.open_dir_btn.config(state="normal")
        if st.log_path:
            self.last = st   # the log button reads .log_path
            self.open_log_btn.config(state="normal")
        self.refresh_buttons()
        head = f"Interrompido: {st.stopped}." if st.stopped else "Concluído."
        (messagebox.showwarning if st.errors or st.stopped else messagebox.showinfo)(
            "MailSize", f"{head}\n\nRestaurados {num(st.restored)} emails."
            + (f"\n{num(st.errors)} erro(s): veja no log quais emails e por quê." if st.errors else ""))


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
