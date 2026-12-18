"""Pre-flight checks: is classic Outlook here, and does its bitness match this build?

MailSize reads mail through Extended MAPI, which only classic Outlook for Windows
(Microsoft 365 Apps / Office 2016+) provides. The new Outlook (olk.exe) has no MAPI.
MAPI also loads Outlook's DLLs into this process, so a 64-bit MailSize needs 64-bit
Office and a 32-bit one needs 32-bit Office. With a mismatch MAPI logon fails and
the scan falls back to Outlook COM (local cache only, no backup or delete).
Everything here only reads the registry: no network, no changes.
"""
from __future__ import annotations

import struct
from dataclasses import dataclass, field

APP_BITS = struct.calcsize("P") * 8


@dataclass
class Environment:
    classic_outlook: bool = False
    new_outlook: bool = False           # the new Outlook (olk.exe) app package is installed for this user
    new_outlook_default: bool = False   # classic Outlook's "New Outlook" toggle is on
    office_bits: int | None = None      # 32 / 64, None when unknown
    has_profile: bool = False
    problems: list[str] = field(default_factory=list)   # pt-BR, shown in the window

    @property
    def needs_guidance(self) -> bool:
        """No usable classic Outlook here: show the step-by-step window, not just a warning."""
        return not self.classic_outlook or not self.has_profile

    @property
    def bitness_mismatch(self) -> bool:
        return self.office_bits is not None and self.office_bits != APP_BITS


def _read(root, path: str, name: str | None = None, view: int = 0):
    import winreg

    try:
        with winreg.OpenKey(root, path, 0, winreg.KEY_READ | view) as k:
            return winreg.QueryValueEx(k, name or "")[0] if name is not None else True
    except OSError:
        return None


def _has_subkeys(root, path: str) -> bool:
    import winreg

    try:
        with winreg.OpenKey(root, path) as k:
            return winreg.QueryInfoKey(k)[0] > 0
    except OSError:
        return False


def _new_outlook_installed(winreg) -> bool:
    """The new Outlook is a Store/AppX package: its registration sits under the user's AppModel repository."""
    path = r"Software\Classes\Local Settings\Software\Microsoft\Windows\CurrentVersion\AppModel\Repository\Packages"
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as k:
            for i in range(winreg.QueryInfoKey(k)[0]):
                if winreg.EnumKey(k, i).startswith("Microsoft.OutlookForWindows_"):
                    return True
    except OSError:
        pass
    return False


def check() -> Environment:
    """Inspect the registry. Safe to call on any Windows machine; never raises."""
    env = Environment()
    try:
        import winreg
    except ImportError:  # not Windows
        env.problems.append("O MailSize só funciona no Windows.")
        return env
    HKLM, HKCU = winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER
    views = (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY)

    env.classic_outlook = any(
        _read(HKLM, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE", "", v) for v in views)

    # Click-to-Run (Microsoft 365 Apps) first, then MSI installs of Office 2016+.
    platform = next((p for v in views if (p := _read(HKLM, r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
                                                      "Platform", v))), None)
    bitness = platform or next((b for v in views if (b := _read(HKLM, r"SOFTWARE\Microsoft\Office\16.0\Outlook",
                                                                 "Bitness", v))), None)
    if bitness:
        env.office_bits = 64 if str(bitness).lower() in ("x64", "64") else 32

    env.has_profile = _has_subkeys(HKCU, r"Software\Microsoft\Office\16.0\Outlook\Profiles")
    env.new_outlook = _new_outlook_installed(winreg)
    env.new_outlook_default = _read(HKCU, r"Software\Microsoft\Office\16.0\Outlook\Preferences", "UseNewOutlook") == 1

    if not env.classic_outlook:
        env.problems.append(
            "O Outlook clássico não está instalado. O MailSize precisa do Outlook para Windows "
            "(Microsoft 365 Apps / Office 2016 ou mais novo). O \"novo Outlook\" não serve: ele não tem MAPI.")
    elif not env.has_profile:
        env.problems.append("O Outlook ainda não tem um perfil configurado: abra o Outlook uma vez e entre na sua conta."
                            + (" Use o \"Outlook (classic)\" do menu Iniciar, não o novo Outlook." if env.new_outlook else ""))
    if env.bitness_mismatch:
        want = "x86 (32 bits)" if env.office_bits == 32 else "x64 (64 bits)"
        env.problems.append(
            f"Este MailSize é de {APP_BITS} bits, mas o Office deste PC é de {env.office_bits} bits. "
            f"Baixe a versão {want} do MailSize. Com a versão errada só dá para ver os totais "
            "da cópia local; backup e apagar ficam desativados.")
    return env
