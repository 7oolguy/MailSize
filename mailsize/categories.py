"""Rule-based email categories. Plain conditions on headers and properties, no AI.

Every email gets exactly one *category* (the backup folder it goes in, first
match wins) and any number of *tags* (shown and searchable in the index):

    category: Calendar & contacts > Meetings > Newsletters & automated > Internal > External
    tags:     Attachments, Large

Category folder names are identifiers on disk; keep them stable so that
repeated backups land in the same place.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

MEETINGS, AUTOMATED, INTERNAL, EXTERNAL = "Meetings", "Newsletters & automated", "Internal", "External"
NON_MAIL = "Calendar, contacts & tasks"
CATEGORIES = (NON_MAIL, MEETINGS, AUTOMATED, INTERNAL, EXTERNAL)
TAG_ATTACHMENTS, TAG_LARGE = "Attachments", "Large"
# What people see (app, index, CSV). The values above are identifiers: they name folders on disk and are
# stored in MailSize-index.jsonl, so renaming them would split existing backups. Change labels here instead.
CATEGORY_LABEL = {NON_MAIL: "Calendário, contatos e tarefas", MEETINGS: "Reuniões", AUTOMATED: "Newsletters e automáticos", INTERNAL: "Internos", EXTERNAL: "Externos"}
TAG_LABEL = {TAG_ATTACHMENTS: "Anexos", TAG_LARGE: "Grandes"}
LARGE_BYTES = 10 * 1024 * 1024

# Local parts of addresses that never belong to a person.
_ROBOT = re.compile(r"^(no-?reply|do-?not-?reply|donotreply|noreply[-.\w]*|notifications?|notify|alerts?|"
                    r"mailer-daemon|postmaster|bounces?|newsletters?|marketing)([+._-].*)?$", re.I)
# Header lines that mark mass or machine-generated mail (RFC 2369, RFC 3834, Precedence).
_BULK_HEADER = re.compile(r"^(list-unsubscribe|list-id|auto-submitted:[ \t]*(?!no\b)\S|precedence:\s*(bulk|list|junk)|"
                          r"x-auto-response-suppress:\s*(all|oof)|x-campaign|x-mailchimp|x-sfmc)", re.I | re.M)
# Items that aren't messages: appointments, contacts, contact groups, tasks, notes, journal.
_NON_MAIL_CLASS = re.compile(r"^ipm\.(appointment|contact|distlist|task(?!request)|stickynote|activity)\b", re.I)
# Message classes for reports, auto-replies and rules (delivery/read receipts, out-of-office).
_AUTO_CLASS = re.compile(r"^(report\.|ipm\.note\.rules\.|ipm\.outlook\.recall)", re.I)


@dataclass
class EmailInfo:
    """What the rules need, read from MAPI properties (see backup._email_info)."""
    message_class: str = "IPM.Note"
    sender_smtp: str = ""            # "" when unknown
    sender_is_exchange: bool = False # addrtype EX: an account in the same Exchange org
    recipients_smtp: list[str] = field(default_factory=list)
    recipients_exchange: int = 0     # recipients with addrtype EX (internal by definition)
    headers: str = ""                # PR_TRANSPORT_MESSAGE_HEADERS; empty for sent/draft mail
    size: int = 0
    real_attachments: int = 0        # attachments a person would call attachments (inline images excluded)


def domain(addr: str) -> str:
    return addr.rpartition("@")[2].lower().strip(">") if "@" in addr else ""


def is_internal_domain(d: str, internal: set[str]) -> bool:
    """Exact domain or a subdomain of one (mail.contoso.com counts as contoso.com)."""
    return bool(d) and any(d == i or d.endswith("." + i) for i in internal)


def classify(e: EmailInfo, me: str, internal: set[str]) -> tuple[str, list[str]]:
    """(category, tags) for one email. `me` is the mailbox owner's SMTP address."""
    tags = []
    if e.real_attachments:
        tags.append(TAG_ATTACHMENTS)
    if e.size >= LARGE_BYTES:
        tags.append(TAG_LARGE)

    cls = e.message_class or ""
    if _NON_MAIL_CLASS.match(cls):
        return NON_MAIL, tags
    if cls.lower().startswith("ipm.schedule.meeting"):
        return MEETINGS, tags
    local = e.sender_smtp.partition("@")[0]
    if _AUTO_CLASS.match(cls) or _BULK_HEADER.search(e.headers or "") or (local and _ROBOT.match(local)):
        return AUTOMATED, tags

    from_me = bool(me) and e.sender_smtp.lower() == me.lower()
    if from_me:
        # Mail I sent: external as soon as one recipient is outside the organization.
        outside = [r for r in e.recipients_smtp if r and not is_internal_domain(domain(r), internal)]
        return (EXTERNAL if outside else INTERNAL), tags
    if e.sender_is_exchange or is_internal_domain(domain(e.sender_smtp), internal):
        return INTERNAL, tags
    return EXTERNAL, tags
