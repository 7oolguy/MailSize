"""Step-by-step help when this PC has no usable classic Outlook (see environment.py).

Three ways forward, in the order people should try them: classic Outlook may already be
installed behind the new one; install it (needs a license with desktop apps); or ask IT
to run MailSize on their PC with temporary Full Access to the mailbox.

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
REPO = "https://github.com/7oolguy/MailSize"


def it_request_text(email: str) -> str:
    """Ready-to-send request for IT. Pure function: tested without a window."""
    e = email.strip() or "<meu email>"
    return f"""Olá, TI!

Preciso liberar espaço da minha caixa de correio {e} com o MailSize ({REPO}),
mas o meu PC não tem o Outlook clássico, que o MailSize precisa.

Pode me ajudar com uma destas opções?

A) Instalar o Outlook clássico (Microsoft 365 Apps) no meu PC, se a minha licença incluir os apps de desktop.

B) Rodar o MailSize num PC da TI que tenha o Outlook clássico:
   1. Dar acesso total temporário à minha caixa para a conta da TI:
      Exchange admin center › Caixas de correio › {e} › Delegação › Ler e gerenciar (Full Access)
      ou no PowerShell do Exchange Online:
      Add-MailboxPermission -Identity {e} -User <conta-da-TI> -AccessRights FullAccess -AutoMapping $true
   2. A caixa aparece no Outlook da TI em até cerca de 1 hora e vira um ramo próprio na tabela do MailSize.
   3. Combinarmos o que fazer (só backup, ou backup e apagar) e onde guardar o backup.
   4. Remover o acesso no final:
      Remove-MailboxPermission -Identity {e} -User <conta-da-TI> -AccessRights FullAccess -Confirm:$false

Obrigado!
"""


class GuideDialog(tk.Toplevel):
    """Modal window: find classic Outlook, install it, or ask IT."""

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

        # 3. Ask IT.
        h("3. Sem licença ou sem permissão? Peça para a TI").pack(anchor="w")
        p("A TI pode instalar o Outlook clássico, ou rodar o MailSize num PC dela com acesso total temporário à "
          "sua caixa. A sua caixa aparece como um ramo separado na tabela. Digite o seu email e copie o pedido "
          "pronto:").pack(anchor="w", pady=(2, 6))
        ask = ttk.Frame(body)
        ask.pack(anchor="w", fill="x")
        ttk.Label(ask, text="Seu email:").pack(side="left")
        self.email = tk.StringVar()
        ttk.Entry(ask, textvariable=self.email, width=34).pack(side="left", padx=6)
        ttk.Button(ask, text="Copiar pedido para a TI", command=self.copy_request).pack(side="left")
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

    def copy_request(self):
        self.clipboard_clear()
        self.clipboard_append(it_request_text(self.email.get()))
        self.copied.config(text="Pedido copiado. Cole no email ou no chamado para a TI (Ctrl+V).")
