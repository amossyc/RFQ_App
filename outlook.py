import re
import os
import glob
import sys
import win32com.client
import config
import email_rfq

RFQ_ENTRY_RE = re.compile(
    r"https?://" + re.escape(config.PORTAL_DOMAIN or "your-portal.example.com") + r"/portal-extf?/entry\?access=[A-Za-z0-9]+",
    re.IGNORECASE,
)
RFQ_SENDER = config.SENDER_EMAIL

def get_inbox():
    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")
    return ns.GetDefaultFolder(6)  # 6 = Inbox

def extract_entry_link(text):
    m = RFQ_ENTRY_RE.search(text or "")
    return m.group(0) if m else None

IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp")

def strip_image_attachments(mail):
    """Remove image attachments (e.g. inline signature images) from a mail item."""
    for i in range(mail.Attachments.Count, 0, -1):
        try:
            att = mail.Attachments.Item(i)
            name = str(att.FileName or "").lower()
            if name.endswith(IMAGE_EXTS):
                att.Delete()
        except Exception:
            pass

def reply_done(msg, body="", attachment=None, link=None, html_body=None):
    reply = msg.ReplyAll()  # reply to sender + all other recipients/CC
    strip_image_attachments(reply)  # drop inline signature/logos so only the xlsx remains
    if html_body:
        # HTML reply: summary + completed table + the customer's original message (kept intact)
        top_parts = []
        if link:
            top_parts.append(link)
        if body:
            top_parts.append(body.replace("\n", "<br>"))
        top_parts.append(html_body)
        top = "<br><br>".join(top_parts)
        orig_html = reply.HTMLBody or ""
        if "<body" in orig_html.lower():
            reply.HTMLBody = re.sub(r"(<body[^>]*>)", r"\1" + top + "<br><br><hr><br>", orig_html, count=1, flags=re.IGNORECASE)
        else:
            reply.HTMLBody = "<html><body>" + top + "<br><br>" + orig_html + "</body></html>"
        reply.BodyFormat = 2  # force HTML; do NOT set reply.Body so the customer's table stays intact
    else:
        original = reply.Body  # quoted original message from the sender
        parts = []
        if link:
            parts.append(link)  # portal link pinned to the very top for easy clicking
        if body:
            parts.append(body)
        reply.Body = "\n\n".join(parts) + (("\n\n" + original) if original else "")
    if attachment:
        reply.Attachments.Add(attachment)
    reply.Send()
    return True

PROCESSED_FOLDER = config.PROCESSED_FOLDER
FAILED_FOLDER = config.FAILED_FOLDER

def _get_subfolder(name):
    inbox = get_inbox()
    try:
        return inbox.Folders[name]
    except Exception:
        return inbox.Folders.Add(name)

def get_processed_folder():
    return _get_subfolder(PROCESSED_FOLDER)

def get_failed_folder():
    return _get_subfolder(FAILED_FOLDER)

def move_to_folder(msg, folder):
    """Move an email into the given Outlook folder."""
    try:
        msg.Move(folder)
        return True
    except Exception:
        return False

def move_to_processed(msg):
    """Move a finished RFQ email out of the Inbox into the processed folder."""
    return move_to_folder(msg, get_processed_folder())

def move_to_failed(msg):
    """Move an RFQ email that failed import 3 times into the failed folder."""
    return move_to_folder(msg, get_failed_folder())

PRICELIST_FOLDER = config.PRICELIST_HISTORY_FOLDER

def _scan_for_attachment(match):
    """Find inbox emails that have an attachment whose filename satisfies match(name)."""
    inbox = get_inbox()
    items = inbox.Items
    try:
        items = items.Restrict("[MessageClass]='IPM.Note'")
    except Exception:
        pass
    try:
        items.Sort("[ReceivedTime]", True)
    except Exception:
        pass
    result = []
    for msg in items:
        try:
            if any(match(str(a.FileName)) for a in msg.Attachments):
                result.append({
                    "msg": msg,
                    "subject": msg.Subject,
                    "entry_id": getattr(msg, "EntryID", None),
                })
        except Exception:
            continue
    return result

def _is_pricelist_name(name):
    n = name.lower()
    return n.endswith(".xlsm") and config.PRICELIST_NAME_PATTERN.lower() in n

def _is_no_offer_name(name):
    n = name.lower()
    return n.endswith(".xlsx") and ("no_offer" in n or "no offer" in n or "nooffer" in n)

def get_pricelist_emails():
    """Inbox emails carrying a pricelist (.xlsm matching the pricelist filename pattern)."""
    return _scan_for_attachment(_is_pricelist_name)

def get_no_offer_emails():
    """Inbox emails carrying the no-offer list (.xlsx with 'no offer' in the name)."""
    return _scan_for_attachment(_is_no_offer_name)

def save_pricelist_attachment(msg, dest_dir):
    """Save the pricelist .xlsm attachment into dest_dir; remove old pricelists first."""
    for att in msg.Attachments:
        name = str(att.FileName)
        if _is_pricelist_name(name):
            # old pricelist not kept: remove any existing pricelist .xlsm files
            for old in glob.glob(os.path.join(dest_dir, "*.xlsm")):
                b = os.path.basename(old)
                if config.PRICELIST_NAME_PATTERN.lower() in b.lower() and not b.startswith("~$"):
                    try:
                        os.remove(old)
                    except Exception:
                        pass
            path = os.path.join(dest_dir, name)
            att.SaveAsFile(path)
            return path
    return None

def save_no_offer_attachment(msg, dest_dir):
    """Save the no-offer .xlsx attachment as no_offer.xlsx into dest_dir (overwrite)."""
    for att in msg.Attachments:
        name = str(att.FileName)
        if _is_no_offer_name(name):
            path = os.path.join(dest_dir, "no_offer.xlsx")
            att.SaveAsFile(path)
            return path
    return None

def process_pricelist_emails(dest_dir):
    """Save pricelist attachments into dest_dir and move those emails to the history folder."""
    saved = []
    for e in get_pricelist_emails():
        try:
            path = save_pricelist_attachment(e["msg"], dest_dir)
            if path:
                saved.append(path)
                move_to_folder(e["msg"], _get_subfolder(PRICELIST_FOLDER))
        except Exception as ex:
            print(f"  pricelist save failed ({e['subject']}): {ex}")
    return saved

def process_no_offer_emails(dest_dir):
    """Save the no-offer list into dest_dir and move those emails to the history folder."""
    saved = []
    for e in get_no_offer_emails():
        try:
            path = save_no_offer_attachment(e["msg"], dest_dir)
            if path:
                saved.append(path)
                move_to_folder(e["msg"], _get_subfolder(PRICELIST_FOLDER))
        except Exception as ex:
            print(f"  no_offer save failed ({e['subject']}): {ex}")
    return saved

def _scan_folder(folder, unread_only=False):
    items = folder.Items
    try:
        items = items.Restrict("[MessageClass]='IPM.Note'")
    except Exception:
        pass
    try:
        items.Sort("[ReceivedTime]", True)
    except Exception:
        pass
    result = []
    for msg in items:
        try:
            link = extract_entry_link(msg.Body) or extract_entry_link(msg.HTMLBody)
            if not link:
                continue
            if unread_only and not msg.Unread:
                continue
            result.append({
                "msg": msg,
                "link": link,
                "subject": msg.Subject,
                "entry_id": getattr(msg, "EntryID", None),
            })
        except Exception:
            continue
    return result

def get_rfq_emails(unread_only=False, include_processed=False):
    result = _scan_folder(get_inbox(), unread_only)
    if include_processed:
        for getter in (get_processed_folder, get_failed_folder):
            try:
                result.extend(_scan_folder(getter(), unread_only))
            except Exception:
                pass
    return result

_IMG_W = re.compile(r"<img[^>]*\bwidth\s*=\s*['\"]?(\d+)", re.I)


def _has_wide_image(msg, min_width=300):
    """True when the HTML has an inline picture at least min_width px wide.
    (RFQ screenshots are wide; a signature logo is ~200px -> excluded.)"""
    try:
        for m in _IMG_W.finditer(msg.HTMLBody or ""):
            if int(m.group(1)) >= min_width:
                return True
    except Exception:
        pass
    return False


def _has_image_attachments(msg, min_bytes=2000):
    """True when the message carries a picture attachment (inline screenshots count)."""
    try:
        atts = msg.Attachments
        for i in range(1, atts.Count + 1):
            att = atts.Item(i)
            fn = str(getattr(att, "FileName", "") or "").lower()
            if fn.endswith((".png", ".jpg", ".jpeg", ".bmp", ".gif")):
                try:
                    if int(att.Size) >= min_bytes:
                        return True
                except Exception:
                    return True
    except Exception:
        pass
    return False


def get_email_table_rfqs():
    """Inbox emails with an RFQ in the body and no portal entry link, from pancoship.com.

    kind='table' -> the RFQ is an HTML/text table in the body.
    kind='image' -> the RFQ list is a screenshot (inline image); OCR is used later."""
    inbox = get_inbox()
    items = inbox.Items
    try:
        items = items.Restrict("[MessageClass]='IPM.Note'")
    except Exception:
        pass
    try:
        items.Sort("[ReceivedTime]", True)
    except Exception:
        pass
    result = []
    for msg in items:
        try:
            sender = str(getattr(msg, "SenderEmailAddress", "") or "").lower()
            if not sender.endswith("pancoship.com"):
                continue
            link = extract_entry_link(msg.Body) or extract_entry_link(msg.HTMLBody)
            if link:
                continue
            has_table = ("<table" in (msg.HTMLBody or "").lower()) or email_rfq.has_text_table(msg.Body or "")
            kind = "table"
            if not has_table:
                subj_up = (msg.Subject or "").upper()
                looks_rfq = any(k in subj_up for k in ("RFQ", "FTQ", "QUOTATION", "QUOTE"))
                if not (looks_rfq and _has_image_attachments(msg) and _has_wide_image(msg)):
                    continue
                kind = "image"
            result.append({
                "msg": msg,
                "subject": msg.Subject,
                "entry_id": getattr(msg, "EntryID", None),
                "kind": kind,
            })
        except Exception:
            continue
    return result

def scan(n=50):
    inbox = get_inbox()
    items = inbox.Items
    try:
        items = items.Restrict("[MessageClass]='IPM.Note'")
    except Exception:
        pass
    try:
        items.Sort("[ReceivedTime]", True)
    except Exception:
        pass
    shown = 0
    for msg in items:
        if shown >= n:
            break
        try:
            link = extract_entry_link(msg.Body) or extract_entry_link(msg.HTMLBody)
            unread = "UNREAD" if msg.Unread else "read  "
            print(f"{shown+1:>2}. [{unread}] {str(msg.ReceivedTime)[:16]} | {msg.SenderEmailAddress}")
            print(f"     subj: {msg.Subject}")
            if link:
                print(f"     ENTRY LINK: {link}")
            shown += 1
        except Exception as e:
            shown += 1
            print(f"{shown:>2}. (skipped an item: {e})")

if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "scan":
        scan()
    else:
        print("Usage: python outlook.py scan")
