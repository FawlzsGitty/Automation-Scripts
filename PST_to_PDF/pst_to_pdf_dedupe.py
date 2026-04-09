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
    print("  Launching Outlook COM...")

    # Clear any stale generated COM cache that can cause AttributeError
    try:
        import win32com.client.gencache as gencache
        gencache.EnsureModule('{00062FFF-0000-0000-C000-000000000046}', 0, 9, 6)
    except Exception:
        pass  # Not fatal — just a best-effort cache refresh

    outlook = None
    # Try DispatchEx first (always creates a fresh instance, avoids stale cache)
    for method in ("DispatchEx", "Dispatch"):
        try:
            fn = getattr(win32com.client, method)
            outlook = fn("Outlook.Application")
            # Verify the object actually has GetNamespace before we proceed
            _ = outlook.GetNamespace
            print(f"  COM object obtained via {method}.")
            break
        except Exception as e:
            print(f"  {method} attempt failed: {e}")
            outlook = None

    if outlook is None:
        print("ERROR: Could not create a working Outlook COM object.")
        print("Please make sure Microsoft Outlook is installed and try again.")
        sys.exit(1)

    print("  Waiting for Outlook to initialise (5 s)...")
    time.sleep(5)

    try:
        ns = outlook.GetNamespace("MAPI")
        ns.Logon()
        time.sleep(2)
    except Exception:
        pass

    return outlook


def get_stores_safe(ns, retries=5, delay=3):
    for attempt in range(1, retries + 1):
        try:
            stores = ns.Stores
            _ = stores.Count
            return stores
        except Exception as e:
            print(f"  Stores not ready (attempt {attempt}/{retries}): {e}")
            time.sleep(delay)
    print("ERROR: Outlook Stores could not be accessed after several retries.")
    sys.exit(1)


def open_pst(outlook, pst_path):
    try:
        ns = outlook.GetNamespace("MAPI")
    except AttributeError:
        print("ERROR: Outlook COM object is invalid (AttributeError on GetNamespace).")
        print("")
        print("Fix: delete the stale pywin32 cache by running this in PowerShell, then retry:")
        print(r'  rd /s /q "%LOCALAPPDATA%\Temp\gen_py"')
        print("")
        print("If that does not help, also run:  py -m pip install --upgrade pywin32")
        sys.exit(1)
    abs_path = os.path.abspath(pst_path)
    stores = get_stores_safe(ns)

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
    time.sleep(3)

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
# Text helpers (work on raw strings, NOT COM objects)
# ---------------------------------------------------------------------------

def safe_str(value, fallback=""):
    if value is None:
        return fallback
    try:
        return str(value).strip()
    except Exception:
        return fallback


def strip_html(html):
    text = re.sub(r'<[^>]+>', ' ', html)
    for ent, rep in [('&nbsp;', ' '), ('&lt;', '<'), ('&gt;', '>'), ('&amp;', '&')]:
        text = text.replace(ent, rep)
    text = re.sub(r'\s{3,}', '\n\n', text)
    return text.strip()


def escape_xml(text):
    text = text.replace("&", "&amp;")
    text = text.replace("<", "&lt;")
    text = text.replace(">", "&gt;")
    text = text.replace('"', "&quot;")
    text = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]', '', text)
    return text


# ---------------------------------------------------------------------------
# Extract one email into a plain dict — releases the COM object immediately
# ---------------------------------------------------------------------------

OLK_MAIL_ITEM = 43

def extract_message(com_item, folder_path):
    """
    Pull every field we need out of the COM object into a plain Python dict.
    After this function returns, the COM object is no longer referenced.
    """
    d = {
        "folder":       folder_path,
        "subject":      "",
        "sender":       "",
        "sender_email": "",
        "recipients":   "",
        "date_str":     "(unknown date)",
        "date_dt":      datetime.min,
        "body":         "(no body)",
    }
    try:
        d["subject"]      = safe_str(com_item.Subject)
        d["sender"]       = safe_str(com_item.SenderName)
        d["sender_email"] = safe_str(com_item.SenderEmailAddress)
        d["recipients"]   = safe_str(com_item.To)
    except Exception:
        pass

    # Date
    for attr in ('ReceivedTime', 'SentOn', 'CreationTime'):
        try:
            dt = getattr(com_item, attr)
            if dt:
                native = datetime(dt.year, dt.month, dt.day,
                                  dt.hour, dt.minute, dt.second)
                d["date_dt"]  = native
                d["date_str"] = native.strftime("%Y-%m-%d %H:%M:%S")
                break
        except Exception:
            pass

    # Body — plain text preferred, HTML fallback
    try:
        body = com_item.Body
        if body and body.strip():
            d["body"] = body.strip()
    except Exception:
        pass

    if d["body"] == "(no body)":
        try:
            html = com_item.HTMLBody
            if html:
                d["body"] = strip_html(html)
        except Exception:
            pass

    return d


# ---------------------------------------------------------------------------
# Collect all messages as plain dicts — no COM objects retained
# ---------------------------------------------------------------------------

def collect_messages(folder, records, path="", counter=None):
    """
    Recursively walk the folder tree.
    Each mail item is immediately converted to a dict; the COM object is dropped.
    counter is a mutable list [n] used to print progress without globals.
    """
    if counter is None:
        counter = [0]

    try:
        folder_name = safe_str(folder.Name, "(unnamed)")
    except Exception:
        folder_name = "(unnamed)"

    current_path = f"{path}/{folder_name}" if path else folder_name

    try:
        items = folder.Items
        total = items.Count
        for i in range(1, total + 1):
            try:
                com_item = items.Item(i)
                if com_item.Class == OLK_MAIL_ITEM:
                    record = extract_message(com_item, current_path)
                    records.append(record)
                    counter[0] += 1
                    if counter[0] % 200 == 0:
                        print(f"    Collected {counter[0]} emails so far...")
                # Explicitly release the COM reference
                del com_item
            except Exception as e:
                print(f"  Warning: skipped item {i} in '{current_path}': {e}")
    except Exception as e:
        print(f"  Warning: could not read items in '{current_path}': {e}")

    try:
        sub_count = folder.Folders.Count
        for i in range(1, sub_count + 1):
            try:
                collect_messages(folder.Folders.Item(i), records, current_path, counter)
            except Exception as e:
                print(f"  Warning: skipped subfolder {i} in '{current_path}': {e}")
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Deduplication (operates entirely on plain dicts)
# ---------------------------------------------------------------------------

def normalize_body(body):
    """
    Strip elements that mass-mailing systems personalise per recipient:
      - URLs / tracking links  <https://...>  or  https://...
      - Email addresses
      - Lines that are purely a URL (common in plain-text renderings of HTML mail)
    Then collapse whitespace and return the first 300 chars for fingerprinting.
    """
    text = body.lower()
    # Remove anything inside angle brackets that looks like a URL
    text = re.sub(r'<https?://[^>]*>', '', text)
    # Remove bare URLs
    text = re.sub(r'https?://\S+', '', text)
    # Remove email addresses
    text = re.sub(r'\S+@\S+\.\S+', '', text)
    # Collapse whitespace
    text = re.sub(r'\s+', ' ', text).strip()
    return text[:300]


def make_dup_key(record):
    """
    Fingerprint: sender domain + subject + date (minute precision) + normalised body.
    Using sender *domain* (not full address) catches cases where the from-address
    itself is personalised. Using minute precision on the date allows for bulk-send
    jobs that fire within a 60-second window.
    """
    sender_email = record["sender_email"].lower()
    # Use domain only (right of @) so personalised from-addresses still match
    sender_key = sender_email.split("@")[-1] if "@" in sender_email else sender_email

    subject = record["subject"].lower().strip()

    # Truncate date to the minute so emails sent in the same blast (seconds apart) match
    date_minute = record["date_str"][:16]   # "YYYY-MM-DD HH:MM"

    body_key = normalize_body(record["body"])

    return (sender_key, subject, date_minute, body_key)


def deduplicate(records):
    """
    Returns:
        deduped   – list of dicts, one per unique email.
                    Each dict gains an "all_recipients" list.
        dup_count – number of duplicate copies removed.
    """
    seen = {}       # key -> index in deduped
    deduped = []
    dup_count = 0

    for record in records:
        key = make_dup_key(record)
        recip = record["recipients"]

        if key not in seen:
            record["all_recipients"] = [recip] if recip else []
            seen[key] = len(deduped)
            deduped.append(record)
        else:
            idx = seen[key]
            existing = deduped[idx]
            if recip and recip not in existing["all_recipients"]:
                existing["all_recipients"].append(recip)
            dup_count += 1

    return deduped, dup_count


# ---------------------------------------------------------------------------
# PDF generation (operates entirely on plain dicts)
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


def messages_to_pdf(records, output_path, pst_filename, dup_count, total_raw):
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
        f"Unique emails shown: {len(records)}&nbsp;&nbsp;|&nbsp;&nbsp;"
        f"Duplicate copies removed: {dup_count}",
        styles["subtitle"]
    ))
    story.append(Paragraph(
        f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}",
        styles["subtitle"]
    ))
    story.append(PageBreak())

    for idx, record in enumerate(records, 1):
        if idx % 100 == 0:
            print(f"  Rendering email {idx}/{len(records)}...")

        subject      = escape_xml(record.get("subject") or "(no subject)")
        sender       = escape_xml(record.get("sender", ""))
        sender_email = escape_xml(record.get("sender_email", ""))
        date_str     = escape_xml(record.get("date_str", ""))
        folder_path  = escape_xml(record.get("folder", ""))
        body         = record.get("body", "(no body)")
        all_recips   = record.get("all_recipients", [])

        unique_recips     = list(dict.fromkeys(r for r in all_recips if r))
        recipients_display = escape_xml("; ".join(unique_recips) if unique_recips else "(none)")
        copy_count        = len(all_recips)

        block = [
            Paragraph(f"<b>#{idx}&nbsp; {subject}</b>", styles["subject"]),
            Paragraph(f"<b>From:</b> {sender} &lt;{sender_email}&gt;", styles["header"]),
            Paragraph(f"<b>To:</b> {recipients_display}", styles["header"]),
            Paragraph(f"<b>Date:</b> {date_str}", styles["header"]),
            Paragraph(f"<b>Folder:</b> {folder_path}", styles["header"]),
        ]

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



def get_versioned_path(desired_path):
    """
    If desired_path does not exist yet, return it unchanged.
    If it does exist, find the next free versioned name:
      file.pdf -> file_V2.pdf -> file_V3.pdf -> ...
    The original file is renamed to _V1 on the first collision so the
    series is consistently numbered.
    """
    if not os.path.exists(desired_path):
        return desired_path

    base, ext = os.path.splitext(desired_path)

    # Rename the existing original to _V1 if it isn't versioned yet
    v1_path = f"{base}_V1{ext}"
    if not os.path.exists(v1_path):
        os.rename(desired_path, v1_path)
        print(f"  Existing file renamed to: {os.path.basename(v1_path)}")

    # Find the next free version number
    version = 2
    while True:
        candidate = f"{base}_V{version}{ext}"
        if not os.path.exists(candidate):
            print(f"  Output will be saved as: {os.path.basename(candidate)}")
            return candidate
        version += 1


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
    output_path = get_versioned_path(output_path)

    print("Starting Outlook COM interface...")
    outlook = get_outlook()

    print(f"Opening PST: {pst_path}")
    ns, root_folder, display_name = open_pst(outlook, pst_path)

    print("Scanning folders and collecting emails (extracting data immediately)...")
    records = []
    collect_messages(root_folder, records)
    total_raw = len(records)
    print(f"Found {total_raw} email(s).")

    # PST can be closed now — all data is in plain Python dicts
    print("Closing PST store...")
    close_pst(ns, display_name)

    if not records:
        print("No emails found. Nothing to export.")
        sys.exit(0)

    print("Deduplicating broadcast emails...")
    deduped, dup_count = deduplicate(records)
    print(f"  {total_raw} total → {len(deduped)} unique "
          f"({dup_count} duplicate {'copy' if dup_count == 1 else 'copies'} removed)")

    if args.sort == "date":
        print("Sorting by date...")
        deduped.sort(key=lambda r: r.get("date_dt", datetime.min))
    elif args.sort == "folder":
        print("Sorting by folder...")
        deduped.sort(key=lambda r: r.get("folder", ""))

    print(f"Writing PDF to: {output_path}")
    messages_to_pdf(deduped, output_path, os.path.basename(pst_path), dup_count, total_raw)

    size_mb = os.path.getsize(output_path) / (1024 * 1024)
    print(f"\nDone!  {output_path}  ({size_mb:.1f} MB)")


if __name__ == "__main__":
    main()
