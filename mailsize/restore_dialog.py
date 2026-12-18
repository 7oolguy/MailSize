"""Restore window: pick which backed-up folders go back into the mailbox.

Lists, per mailbox, every folder of a backup that has emails deleted from the mailbox and not yet
restored. Clicking a folder toggles it; clicking a mailbox toggles all of its folders. The result
(selection + "separate folder" choice) is read by the main window, which runs restore.run.
"""
from __future__ import annotations

import tkinter as tk
from tkinter import ttk

from mailsize import restore


class RestoreDialog(tk.Toplevel):
    def __init__(self, master, roots: list[str], fmt_num, fmt_size):
        super().__init__(master)
        self.title("Restaurar emails do backup")
        self.geometry("760x520")
        self.transient(master)
        self.grab_set()
        self.result: tuple[dict[str, set[str]], bool] | None = None
        self.num, self.human = fmt_num, fmt_size
        self.items = restore.summary(roots)          # (root, mailbox, folder) -> (emails, bytes)
        self.chosen: set[tuple[str, str, str]] = set()
        self.rows: dict[str, object] = {}            # tree iid -> (root, mailbox) or (root, mailbox, folder)

        ttk.Label(self, padding=(10, 10, 10, 4), wraplength=720, justify="left", text=(
            "Estes são os emails do backup que foram apagados da caixa e ainda não foram restaurados. "
            "Marque as pastas que devem voltar. Cada email volta para a pasta de onde saiu (a pasta é "
            "recriada se não existir mais), com datas, remetente e anexos.")).pack(fill="x")

        box = ttk.Frame(self, padding=(10, 0))
        box.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(box, columns=("act", "count", "size"), show="tree headings", selectmode="none")
        self.tree.heading("#0", text="Caixa / Pasta")
        self.tree.column("#0", width=380, stretch=True)
        for c, label, w in (("act", "Restaurar", 90), ("count", "Emails", 90), ("size", "Tamanho", 100)):
            self.tree.heading(c, text=label)
            self.tree.column(c, width=w, anchor="e" if c != "act" else "center", stretch=False)
        self.tree.tag_configure("mailbox", background="#c3d6ee", font=("Segoe UI", 10, "bold"))
        scroll = ttk.Scrollbar(box, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.tree.bind("<Button-1>", self.on_click)

        by_mailbox: dict[tuple[str, str], list] = {}
        for (root, mbx, folder), v in sorted(self.items.items()):
            by_mailbox.setdefault((root, mbx), []).append((folder, v))
        for (root, mbx), folders in by_mailbox.items():
            n, b = sum(v[0] for _, v in folders), sum(v[1] for _, v in folders)
            parent = self.tree.insert("", "end", text=mbx, values=("☐", fmt_num(n), fmt_size(b)), open=True, tags=("mailbox",))
            self.rows[parent] = (root, mbx)
            for folder, (n, b) in folders:
                iid = self.tree.insert(parent, "end", text=folder or "(raiz)", values=("☐", fmt_num(n), fmt_size(b)))
                self.rows[iid] = (root, mbx, folder)

        self.separate = tk.BooleanVar(value=False)
        ttk.Checkbutton(self, variable=self.separate, padding=(10, 6), text=(
            f"Colocar tudo numa pasta separada \"{restore.SEPARATE_FOLDER}\" (com as mesmas subpastas), "
            "em vez das pastas originais")).pack(anchor="w")
        self.total = ttk.Label(self, padding=(10, 0))
        self.total.pack(anchor="w")
        btns = ttk.Frame(self, padding=10)
        btns.pack(fill="x")
        self.ok = ttk.Button(btns, text="Restaurar…", command=self.accept, state="disabled")
        self.ok.pack(side="right")
        ttk.Button(btns, text="Cancelar", command=self.destroy).pack(side="right", padx=8)
        self.repaint()

    def leaves(self, iid) -> list[tuple[str, str, str]]:
        node = self.rows[iid]
        return [self.rows[c] for c in self.tree.get_children(iid)] if len(node) == 2 else [node]

    def on_click(self, event):
        iid = self.tree.identify_row(event.y)
        if not iid or iid not in self.rows or self.tree.identify_element(event.x, event.y) == "Treeitem.indicator":
            return
        keys = self.leaves(iid)
        if all(k in self.chosen for k in keys):
            self.chosen.difference_update(keys)
        else:
            self.chosen.update(keys)
        self.repaint()

    def repaint(self):
        for iid in self.rows:
            keys = self.leaves(iid)
            on = sum(k in self.chosen for k in keys)
            self.tree.set(iid, "act", "☑" if on == len(keys) else ("◩" if on else "☐"))
        n = sum(self.items[k][0] for k in self.chosen)
        b = sum(self.items[k][1] for k in self.chosen)
        self.total.config(text=f"Selecionados: {self.num(n)} emails ({self.human(b)})" if n else
                          "Nenhuma pasta selecionada" if self.items else
                          "Nada para restaurar: todos os emails deste backup ainda estão na caixa ou já foram restaurados.")
        self.ok.config(state="normal" if n else "disabled")

    def accept(self):
        sel: dict[str, set[str]] = {}
        for root, _, folder in self.chosen:
            sel.setdefault(root, set()).add(folder)
        self.result = (sel, self.separate.get())
        self.destroy()
