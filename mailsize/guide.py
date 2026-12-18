"""Step-by-step help when this PC has no usable classic Outlook (see environment.py).

Two ways forward, in the order people should try them: classic Outlook may already be
installed behind the new one, or install it (needs a license with desktop apps).

The two links only ask Windows to open Microsoft's own pages in the user's browser, and only
on click: MailSize itself still makes no network connections (see PRIVACY.md).
"""
from __future__ import annotations

import os
import tkinter as tk
from tkinter import ttk

from mailsize.environment import Environment

# Official Microsoft pages (from Microsoft Learn / Microsoft Support).
URL_CLASSIC_OUTLOOK = ("https://support.microsoft.com/office/"
                       "install-or-reinstall-classic-outlook-on-a-windows-pc-5c94902b-31a5-4274-abb0-b07f4661edf5")
URL_INSTALL_M365 = ("https://support.microsoft.com/office/"   # official "Download and install Microsoft 365" article
                    "download-and-install-or-reinstall-microsoft-365-or-office-2021-on-a-pc-or-mac-4414eaaf-0478-48be-9c42-23adc4716658")


class GuideDialog(tk.Toplevel):
    """Modal window: find classic Outlook, or install it."""

    def __init__(self, parent: tk.Misc, env: Environment):
        super().__init__(parent)
        self.title("MailSize: Outlook clássico não encontrado")
        self.transient(parent)
        self.resizable(False, False)
        body = ttk.Frame(self, padding=16)
        body.pack(fill="both", expand=True)
        wrap = 560
        h = lambda text: ttk.Label(body, text=text, font=("Segoe UI", 10, "bold"))
        p = lambda text: ttk.Label(body, text=text, wraplength=wrap, justify="left")

        title = ("O Outlook clássico não está instalado neste PC." if not env.classic_outlook
                 else "O Outlook clássico ainda não tem um perfil configurado neste PC.")
        ttk.Label(body, text=title, font=("Segoe UI", 12, "bold")).pack(anchor="w")
        p("O MailSize precisa do Outlook clássico para Windows (Microsoft 365 Apps / Office 2016 ou mais novo). "
          "O novo Outlook, o Outlook na web e o Outlook para Mac não servem: eles não têm a interface (MAPI) "
          "que o MailSize usa.").pack(anchor="w", pady=(4, 12))

        # 1. Maybe it's already here.
        h("1. Talvez ele já esteja aqui").pack(anchor="w")
        step1 = "Procure “Outlook (classic)” no menu Iniciar. Se aparecer, abra, entre na sua conta uma vez e " \
                "depois abra o MailSize de novo."
        if env.new_outlook or env.new_outlook_default:
            step1 += " Este PC usa o novo Outlook: se o botão “Novo Outlook” (canto superior direito) estiver " \
                     "ligado, desligue-o para voltar ao clássico."
        p(step1).pack(anchor="w", pady=(2, 12))

        # 2. Install it.
        h("2. Instalar o Outlook clássico").pack(anchor="w")
        p("Precisa de uma licença com os apps de desktop: Microsoft 365 E3/E5, Business Standard/Premium ou "
          "Apps for business/enterprise. E1, Business Basic e F1/F3 não incluem. A instalação pede "
          "administrador do PC; na sua organização, normalmente quem instala é a TI.").pack(anchor="w", pady=(2, 6))
        links = ttk.Frame(body)
        links.pack(anchor="w", pady=(0, 12))
        ttk.Button(links, text="Baixar o Outlook clássico (página da Microsoft)",
                   command=lambda: self.open_url(URL_CLASSIC_OUTLOOK)).pack(side="left")
        ttk.Button(links, text="Instalar o Microsoft 365 (conta de trabalho)",
                   command=lambda: self.open_url(URL_INSTALL_M365)).pack(side="left", padx=(8, 0))

        self.copied = ttk.Label(body, text="", foreground="#2e7d32")
        self.copied.pack(anchor="w", pady=(4, 0))

        ttk.Separator(body).pack(fill="x", pady=12)
        foot = ttk.Frame(body)
        foot.pack(fill="x")
        ttk.Label(foot, text="Os botões de link só abrem páginas da Microsoft no seu navegador. "
                             "O MailSize não baixa nem envia nada.", foreground="#666",
                  wraplength=430, justify="left").pack(side="left")
        ttk.Button(foot, text="Fechar", command=self.destroy).pack(side="right")

        self.bind("<Escape>", lambda _: self.destroy())
        self.grab_set()
        self.focus_set()

    def open_url(self, url: str):
        """Hand the address to Windows, which opens it in the default browser (MailSize does no networking)."""
        try:
            os.startfile(url)
        except OSError:
            self.clipboard_clear()
            self.clipboard_append(url)
            self.copied.config(text="Não deu para abrir o navegador: o endereço foi copiado.")
