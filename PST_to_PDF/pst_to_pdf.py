#!/usr/bin/env python3
"""
PST to PDF Converter (Windows)
Requires: pip install pywin32 reportlab
Run:      py pst_to_pdf.py "C:\path\to\file.pst"
"""

import sys
import os
import re
import time
import argparse
from datetime import datetime

try:
    import win32com.client
    import pywintypes
except ImportError:
    print("ERROR: pywin32 not installed.  Run:  py -m pip install pywin32")
    sys.exit(1)

try:
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.lib import colors
    from reportlab.platypus import (
        SimpleDocTemplate, Paragraph, Spacer,
        HRFlowable, PageBreak, KeepTogether
    )
    from reportlab.lib.enums import TA_CENTER
except ImportError:
    print("ERROR: reportlab not installed.  Run:  py -m pip install reportlab")
    sys.exit(1)


# ---------------------------------------------------------------------------
# Outlook COM helpers
# ---------------------------------------------------------------------------

def get_outlook():
    """Launch Outlook COM and wait until it is ready."""
    print("  Launching Outlook COM...")
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
    except Exception as e:
        print(f"ERROR: Could not launch Outlook COM: {e}")
        print("Make sure Microsoft Outlook is installed.")
        sys.exit(1)

    # Give Outlook time to fully initialise before we touch Stores
    print("  Waiting for Outlook to initialise (5 s)...")
    time.sleep(5)

    # Force MAPI to connect
    try:
        ns = outlook.GetNamespace("MAPI")
        ns.Logon()          # may be a no-op if already logged in — that's fine
        time.sleep(2)
    except Exception:
        pass                # Logon() is optional; ignore errors

    return outlook


def get_stores_safe(ns, retries=5, delay=3):
    """Return ns.Stores with retries to survive 0x9ac40111 timing errors."""
    for attempt in range(1, retries + 1):
        try:
            stores = ns.Stores
            _ = stores.Count   # force evaluation
            return stores
        except Exception as e:
            print(f"  Stores not ready (attempt {attempt}/{retries}): {e}")
            time.sleep(delay)
    print("ERROR: Outlook Stores could not be accessed after several retries.")
    print("Please make sure Outlook is fully open and logged in, then try again.")
    sys.exit(1)


def open_pst(outlook, pst_path):
    """Add the PST as a store and return (namespace, root_folder, display_name)."""
    ns = outlook.GetNamespace("MAPI")
    abs_path = os.path.abspath(pst_path)

    stores = get_stores_safe(ns)

    # Check if already open
    for i in range(1, stores.Count + 1):
        try:
            store = stores.Item(i)
            if store.FilePath.lower() == abs_path.lower():
                print("  (PST was already open in Outlook)")
                return ns, store.GetRootFolder(), store.DisplayName
        except Exception:
            pass

    print("  Adding PST store to Outlook...")
    ns.AddStore(abs_path)
    time.sleep(3)   # give Outlook a moment to register it

    stores = get_stores_safe(ns)
    for i in range(1, stores.Count + 1):
        try:
            store = stores.Item(i)
            if store.FilePath.lower() == abs_path.lower():
                return ns, store.GetRootFolder(), store.DisplayName
        except Exception:
            pass

    print("ERROR: Could not locate the PST store after adding it.")
    sys.exit(1)


def close_pst(ns, display_name):
    try:
        stores = get_stores_safe(ns, retries=3, delay=2)
        for i in range(1, stores.Count + 1):
            try:
                store = stores.Item(i)
                if store.DisplayName == display_name:
                    ns.RemoveStore(store.GetRootFolder())
                    return
            except Exception:
                pass
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Message collection
# ---------------------------------------------------------------------------

OLK_MAIL_ITEM = 43   # olMailItem (correct constant value)

def collect_messages(folder, messages, path=""):
    try:
        folder_name = folder.Name
    except Exception:
        folder_name = "(unnamed)"

    current_path = f"{path}/{folder_name}" if path else folder_name

    try:
        items = folder.Items
        total = items.Count
        for i in range(1, total + 1):
            try:
                item = items.Item(i)
                if item.Class == OLK_MAIL_ITEM:
                    messages.append((current_path, item))
            except Exception as e:
                print(f"  Warning: skipped item {i} in '{current_path}': {e}")
    except Exception as e:
        print(f"  Warning: could not read items in '{current_path}': {e}")

    try:
        sub_count = folder.Folders.Count
        for i in range(1, sub_count + 1):
            try:
                collect_messages(folder.Folders.Item(i), messages, current_path)
            except Exception as e:
                print(f"  Warning: skipped subfolder {i} in '{current_path}': {e}")
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Text helpers
# ---------------------------------------------------------------------------

def safe_str(value, fallback=""):
    if value is None:
        return fallback
    try:
        return str(value).strip()
    except Exception:
        return fallback


def get_body(item):
    try:
        body = item.Body
        if body and body.strip():
            return body.strip()
    except Exception:
        pass
    try:
        html = item.HTMLBody
        if html:
            text = re.sub(r'<[^>]+>', ' ', html)
            for ent, rep in [('&nbsp;',' '),('&lt;','<'),('&gt;','>'),('&amp;','&')]:
                text = text.replace(ent, rep)
            text = re.sub(r'\s{3,}', '\n\n', text)
            return text.strip()
    except Exception:
        pass
    return "(no body)"


def format_date(item):
    for attr in ('ReceivedTime', 'SentOn', 'CreationTime'):
        try:
            dt = getattr(item, attr)
            if dt:
                return datetime(dt.year, dt.month, dt.day,
                                dt.hour, dt.minute, dt.second).strftime("%Y-%m-%d %H:%M:%S")
        except Exception:
            pass
    return "(unknown date)"


def sort_key_date(entry):
    _, item, _ = entry
    for attr in ('ReceivedTime', 'SentOn'):
        try:
            dt = getattr(item, attr)
            if dt:
                return datetime(dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second)
        except Exception:
            pass
    return datetime.min


# ---------------------------------------------------------------------------
# Deduplication
# ---------------------------------------------------------------------------

def make_duplicate_key(item):
    """
    Build a fingerprint for an email based on sender + subject + date + body
    snippet. Two copies of the same broadcast email will share this key
    regardless of who they were addressed to.
    """
    try:
        sender  = safe_str(item.SenderEmailAddress).lower()
        subject = safe_str(item.Subject).lower().strip()
        date    = format_date(item)
        # Use first 200 chars of body as a cheap content fingerprint
        body_snippet = get_body(item)[:200].strip().lower()
        return (sender, subject, date, body_snippet)
    except Exception:
        return None


def deduplicate_messages(messages):
    """
    Group messages by duplicate key.
    Returns:
        deduped   – list of (folder_path, item, all_recipients)
                    one entry per unique email; all_recipients is a combined
                    list of every To: line seen across duplicates.
        dup_count – total number of duplicate copies removed
    """
    seen = {}       # key -> index in deduped list
    deduped = []    # (folder_path, item, [recipient strings])
    dup_count = 0

    for folder_path, item in messages:
        key = make_duplicate_key(item)
        recipients = safe_str(item.To) if hasattr(item, 'To') else ""

        if key is None:
            # Can't fingerprint — keep as-is
            deduped.append((folder_path, item, [recipients]))
            continue

        if key not in seen:
            seen[key] = len(deduped)
            deduped.append((folder_path, item, [recipients]))
        else:
            # It's a duplicate — merge recipient into existing entry
            existing_idx = seen[key]
            fp, it, rec_list = deduped[existing_idx]
            if recipients and recipients not in rec_list:
                rec_list.append(recipients)
            deduped[existing_idx] = (fp, it, rec_list)
            dup_count += 1

    return deduped, dup_count


def escape_xml(text):
    text = text.replace("&", "&amp;")
    text = text.replace("<", "&lt;")
    text = text.replace(">", "&gt;")
    text = text.replace('"', "&quot;")
    text = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]', '', text)
    return text


# ---------------------------------------------------------------------------
# PDF generation
# ---------------------------------------------------------------------------

def build_styles():
    base = getSampleStyleSheet()
    return {
        "title": ParagraphStyle(
            "DocTitle", parent=base["Title"],
            fontSize=22, leading=28,
            textColor=colors.HexColor("#1a1a2e"),
            alignment=TA_CENTER,
        ),
        "subtitle": ParagraphStyle(
            "DocSub", parent=base["Normal"],
            fontSize=11, leading=16,
            textColor=colors.grey, alignment=TA_CENTER,
        ),
        "subject": ParagraphStyle(
            "EmailSubject", parent=base["Heading2"],
            fontSize=12, leading=16,
            textColor=colors.HexColor("#1a1a2e"),
            spaceAfter=4,
        ),
        "header": ParagraphStyle(
            "EmailHeader", parent=base["Normal"],
            fontSize=9, leading=13,
            textColor=colors.HexColor("#333333"),
            backColor=colors.HexColor("#f0f0f0"),
            leftIndent=6, rightIndent=6,
            spaceAfter=2,
        ),
        "body": ParagraphStyle(
            "EmailBody", parent=base["Normal"],
            fontSize=9, leading=13,
            textColor=colors.HexColor("#222222"),
            spaceAfter=4,
            wordWrap="CJK",
        ),
        "dup_note": ParagraphStyle(
            "DupNote", parent=base["Normal"],
            fontSize=8, leading=11,
            textColor=colors.HexColor("#7a5c00"),
            backColor=colors.HexColor("#fff8dc"),
            leftIndent=6, rightIndent=6,
            spaceAfter=2,
        ),
    }


def messages_to_pdf(messages, output_path, pst_filename, dup_count, total_raw):
    """
    messages  : list of (folder_path, item, all_recipients)
    dup_count : number of duplicate copies that were removed
    total_raw : original email count before deduplication
    """
    doc = SimpleDocTemplate(
        output_path,
        pagesize=letter,
        leftMargin=0.75*inch, rightMargin=0.75*inch,
        topMargin=0.75*inch,  bottomMargin=0.75*inch,
        title=f"Email Export - {pst_filename}",
        author="PST to PDF Converter",
    )

    styles = build_styles()
    story = []

    # Cover page
    story.append(Spacer(1, 2*inch))
    story.append(Paragraph("Email Export", styles["title"]))
    story.append(Spacer(1, 0.15*inch))
    story.append(Paragraph(escape_xml(f"Source: {pst_filename}"), styles["subtitle"]))
    story.append(Spacer(1, 0.1*inch))
    story.append(Paragraph(
        f"Total emails in PST: {total_raw}&nbsp;&nbsp;|&nbsp;&nbsp;"
        f"Unique emails shown: {len(messages)}&nbsp;&nbsp;|&nbsp;&nbsp;"
        f"Duplicate copies removed: {dup_count}",
        styles["subtitle"]
    ))
    story.append(Paragraph(
        f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}",
        styles["subtitle"]
    ))
    story.append(PageBreak())

    for idx, (folder_path, item, all_recipients) in enumerate(messages, 1):
        if idx % 100 == 0:
            print(f"  Rendering email {idx}/{len(messages)}...")

        try:
            subject      = safe_str(item.Subject, "(no subject)")
            sender       = safe_str(item.SenderName)
            sender_email = safe_str(item.SenderEmailAddress)
            date_str     = format_date(item)
            body         = get_body(item)
        except Exception as e:
            subject = "(unreadable message)"
            sender = sender_email = date_str = ""
            all_recipients = []
            body = f"Could not read this message: {e}"

        # Build recipient display
        unique_recipients = list(dict.fromkeys(r for r in all_recipients if r))
        recipients_display = "; ".join(unique_recipients) if unique_recipients else "(none)"
        copy_count = len(all_recipients)

        block = [
            Paragraph(f"<b>#{idx}&nbsp; {escape_xml(subject)}</b>", styles["subject"]),
            Paragraph(f"<b>From:</b> {escape_xml(sender)} &lt;{escape_xml(sender_email)}&gt;", styles["header"]),
            Paragraph(f"<b>To:</b> {escape_xml(recipients_display)}", styles["header"]),
            Paragraph(f"<b>Date:</b> {escape_xml(date_str)}", styles["header"]),
            Paragraph(f"<b>Folder:</b> {escape_xml(folder_path)}", styles["header"]),
        ]

        # Duplicate notice banner (only shown if this email had duplicates)
        if copy_count > 1:
            extra = copy_count - 1
            block.append(Paragraph(
                f"&#9432;&nbsp; <b>Sent to {copy_count} recipients</b> — "
                f"{extra} duplicate {'copy' if extra == 1 else 'copies'} removed. "
                f"All recipients listed in the To field above.",
                styles["dup_note"]
            ))

        block.append(Spacer(1, 6))

        for para in body.split("\n"):
            para = para.strip()
            if para:
                block.append(Paragraph(escape_xml(para), styles["body"]))

        block.append(Spacer(1, 8))
        block.append(HRFlowable(
            width="100%", thickness=0.5,
            color=colors.HexColor("#cccccc"), spaceAfter=12
        ))

        try:
            story.append(KeepTogether(block[:5]))
            story.extend(block[5:])
        except Exception:
            story.extend(block)

    print("Building PDF (this may take a moment for large mailboxes)...")
    doc.build(story)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Convert an Outlook .pst file to a single PDF (Windows)."
    )
    parser.add_argument("pst_file", help="Path to the .pst file")
    parser.add_argument("-o", "--output", help="Output PDF path (default: <pst_name>.pdf)")
    parser.add_argument(
        "--sort", choices=["date", "folder", "none"], default="date",
        help="Sort order: date (default), folder, or none"
    )
    args = parser.parse_args()

    pst_path = args.pst_file
    if not os.path.isfile(pst_path):
        print(f"ERROR: File not found: {pst_path}")
        sys.exit(1)

    output_path = args.output or os.path.splitext(pst_path)[0] + ".pdf"

    print("Starting Outlook COM interface...")
    outlook = get_outlook()

    print(f"Opening PST: {pst_path}")
    ns, root_folder, display_name = open_pst(outlook, pst_path)

    print("Scanning folders and collecting emails...")
    messages = []
    collect_messages(root_folder, messages)
    print(f"Found {len(messages)} email(s).")

    if not messages:
        print("No emails found. Nothing to export.")
        close_pst(ns, display_name)
        sys.exit(0)

    total_raw = len(messages)

    print("Deduplicating broadcast emails...")
    # Wrap each entry as (folder_path, item) before dedup
    deduped, dup_count = deduplicate_messages(messages)
    print(f"  {total_raw} total copies → {len(deduped)} unique emails "
          f"({dup_count} duplicate {'copy' if dup_count == 1 else 'copies'} removed)")

    if args.sort == "date":
        print("Sorting by date...")
        deduped.sort(key=sort_key_date)
    elif args.sort == "folder":
        print("Sorting by folder...")
        deduped.sort(key=lambda x: x[0])

    print(f"Writing PDF to: {output_path}")
    messages_to_pdf(deduped, output_path, os.path.basename(pst_path), dup_count, total_raw)

    print("Closing PST store...")
    close_pst(ns, display_name)

    size_mb = os.path.getsize(output_path) / (1024 * 1024)
    print(f"\nDone!  {output_path}  ({size_mb:.1f} MB)")


if __name__ == "__main__":
    main()
