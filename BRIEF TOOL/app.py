import win32com.client
import pythoncom
import webview
import threading
import pystray
from PIL import Image
from datetime import datetime, timedelta
import os
import re

import slm_classifier as slm          # <-- local SLM (Ollama) with keyword fallback

# How long one refresh may wait for the SLM before falling back to keywords
# for the remaining (not yet classified) emails. They get picked up next refresh.
SLM_TIME_BUDGET_SEC = 20

# ================= KEYWORDS (fallback when the SLM is unavailable) =================
VACATION_KEYWORDS = [
    "leave", "sick leave", "out of office", "not available",
    "casual leave", "medical leave", "cl", "el", "pl",
    "out of desk", "away from desk", "half day", "vacation"
]

APPROVAL_KEYWORDS = [
    "approval", "approve", "approved", "request approval",
    "sign off", "authorization", "consent"
]

MEETING_KEYWORDS = [
    "urgent", "asap", "as soon as possible", "immediate", "critical",
    "important", "priority", "high priority", "most priority",
    "top most priority", "action required", "deadline",
    "eod", "end of the day", "cob", "close of business"
]

# (the original file defined HIGH_WORDS twice; the second definition always won,
#  so only that one is kept)
HIGH_WORDS    = ["urgent", "asap", "immediate", "critical", "important", "deadline", "action required", "priority"]
MEDIUM_WORDS  = ["request", "pending", "review", "follow up", "reminder"]

# ================= NORMALIZE =================
def normalize(text):
    text = (text or "").lower()
    text = text.replace("_", " ").replace("-", " ")
    return " ".join(text.split())

def match(text, words):
    text = normalize(text)
    return any(re.search(rf"\b{re.escape(w)}\b", text) for w in words)

# ================= PRIORITY (keyword fallback) =================
def classify(subject, sender):
    combined = normalize(subject + " " + sender)
    if match(combined, HIGH_WORDS):
        return "high"
    if match(combined, MEDIUM_WORDS) or "manager" in combined:
        return "medium"
    return "low"

def classify_keywords(subject, sender):
    """Old keyword logic, returned in the same shape as the SLM result."""
    if match(subject, APPROVAL_KEYWORDS):
        category = "approval"
    elif match(subject, VACATION_KEYWORDS):
        category = "vacation"
    else:
        category = "other"
    return {"category": category, "priority": classify(subject, sender)}

# ================= OUTLOOK CONNECTION =================
def get_namespace():
    pythoncom.CoInitialize()
    try:
        outlook = win32com.client.GetActiveObject("Outlook.Application")
    except Exception:
        outlook = win32com.client.Dispatch("Outlook.Application")
    return outlook.GetNamespace("MAPI")

# ================= MEETINGS =================
def get_meetings(ns):
    meetings = []
    try:
        calendar = ns.GetDefaultFolder(9)
        items    = calendar.Items

        # CRITICAL: IncludeRecurrences must be set BEFORE Sort
        items.IncludeRecurrences = True
        items.Sort("[Start]")

        now   = datetime.now()
        today = now.date()

        start_str   = f"{today.month}/{today.day}/{today.year} 12:00 AM"
        end_str     = f"{today.month}/{today.day}/{today.year} 11:59 PM"
        restriction = f"[Start] >= '{start_str}' AND [Start] <= '{end_str}'"
        restricted  = items.Restrict(restriction)

        for appt in restricted:
            try:
                start     = appt.Start
                end       = appt.End
                subject   = appt.Subject or "(No Subject)"
                entry_id  = appt.EntryID
                organizer = getattr(appt, "Organizer", "") or ""
                location  = getattr(appt, "Location",  "") or ""

                start_dt = datetime(start.year, start.month, start.day,
                                    start.hour, start.minute)
                end_dt   = datetime(end.year, end.month, end.day,
                                    end.hour, end.minute)

                duration   = int((end_dt - start_dt).total_seconds() / 60)
                diff_min   = (start_dt - now).total_seconds() / 60
                is_ongoing = (-duration <= diff_min < 0)

                if is_ongoing:
                    priority, status = "high",   " 🔴 NOW"
                elif diff_min < 0:
                    priority, status = "low",    " ✓ Done"
                elif diff_min < 30:
                    priority, status = "high",   ""
                elif diff_min < 120:
                    priority, status = "medium", ""
                else:
                    priority, status = "low",    ""

                time_str = start_dt.strftime('%I:%M %p')
                preview  = f"Organizer: {organizer}" if organizer else ""
                if location:
                    preview += (f" | {location}" if preview else f"Location: {location}")

                meetings.append({
                    "text":     (f"{time_str} – {end_dt.strftime('%I:%M %p')} "
                                 f"({duration}m){status} — {subject}"),
                    "subject":  subject,
                    "sender":   organizer or "Unknown Organizer",
                    "time":     time_str,
                    "preview":  preview,
                    "id":       entry_id,
                    "priority": priority
                })

            except Exception as e:
                print(f"Meeting item error: {e}")
                continue

    except Exception as e:
        print(f"Calendar fetch error: {e}")

    return meetings

# ================= EMAILS =================
def get_emails(ns):
    """
    Fetches ALL emails from the past 24 hours with no cap.
    Each email is classified by the local SLM (category + priority) and routed
    into emails / approvals / vacation. Emails the SLM could not handle (Ollama
    down, time budget exceeded, bad output) use the keyword rules instead.
    """
    emails, approvals, vacation = [], [], []
    try:
        inbox = ns.GetDefaultFolder(6)
        msgs  = inbox.Items
        msgs.Sort("[ReceivedTime]", True)

        now     = datetime.now()
        last_24 = now - timedelta(days=1)

        # ---- pass 1: read everything from Outlook (COM must stay on this thread) ----
        raw = []
        for msg in msgs:
            try:
                rt       = msg.ReceivedTime
                received = datetime(rt.year, rt.month, rt.day,
                                    rt.hour, rt.minute)
                # Stop as soon as we go past 24 hours — list is sorted newest first
                if received < last_24:
                    break

                entry_id = msg.EntryID
                # Only read the (slow) body for mails the SLM hasn't seen yet
                body = ""
                if not slm.is_cached(entry_id):
                    try:
                        body = (msg.Body or "")[:3000]
                    except Exception:
                        body = ""

                raw.append({
                    "id":      entry_id,
                    "subject": msg.Subject or "",
                    "sender":  str(msg.SenderName or ""),
                    "body":    body,
                    "time":    received.strftime('%H:%M'),
                })
            except Exception:
                continue

        # ---- pass 2: SLM classification (cached, time-boxed) ----
        ai = slm.classify_many(raw, budget=SLM_TIME_BUDGET_SEC)

        # ---- pass 3: route into buckets ----
        for r in raw:
            res    = ai.get(r["id"])
            source = "ai"
            if res is None:
                res    = classify_keywords(r["subject"], r["sender"])
                source = "keywords"

            entry = {
                "text":     f"{r['time']} — {r['subject']}",
                "subject":  r["subject"],
                "sender":   r["sender"],
                "time":     r["time"],
                "id":       r["id"],
                "priority": res["priority"],
                "source":   source,          # "ai" or "keywords" (UI may ignore it)
            }

            if res["category"] == "approval":
                approvals.append(entry)
            elif res["category"] == "vacation":
                vacation.append(entry)
            else:
                emails.append(entry)

    except Exception as e:
        print(f"Email fetch error: {e}")

    # No cap — return everything received in the last 24 hours
    return emails, approvals, vacation

# ================= MAIN DATA FETCH =================
def get_data():
    try:
        ns = get_namespace()
    except Exception as e:
        print(f"Outlook connect error: {e}")
        return {
            "emails": [], "meetings": [],
            "approvals": [], "vacation": [],
            "error": "Cannot connect to Outlook. Please ensure Outlook is open."
        }

    emails, approvals, vacation = get_emails(ns)
    meetings                    = get_meetings(ns)

    return {
        "emails":    emails,
        "meetings":  meetings,
        "approvals": approvals,
        "vacation":  vacation,
        "error":     ""
    }

# ================= OPEN ITEM =================
def open_item(entry_id):
    try:
        ns   = get_namespace()
        item = ns.GetItemFromID(entry_id)
        item.Display()
    except Exception as e:
        print(f"Open item error: {e}")

# ================= JS API =================
class API:
    def load(self):
        return get_data()

    def refresh(self):
        return get_data()

    def open_item(self, entry_id):
        open_item(entry_id)

    def hide(self):
        window.hide()

    def maximize(self):
        window.maximize()

    def restore(self):
        window.restore()

# ================= WINDOW =================
def create_window():
    global window
    screen = webview.screens[0]

    window = webview.create_window(
        "BriefDesk",
        os.path.abspath("index.html"),
        width=420,
        height=640,
        x=screen.width  - 440,
        y=screen.height - 680,
        resizable=True,
        js_api=API()
    )

    webview.start()

# ================= TRAY =================
def setup_tray():
    icon = pystray.Icon(
        "BriefDesk",
        Image.open("icon.ico"),
        "BriefDesk",
        pystray.Menu(
            pystray.MenuItem("Open",     lambda i, x: window.show()),
            pystray.MenuItem("Refresh",  lambda i, x: window.evaluate_js("loadData()"))
        )
    )
    icon.run()

# ================= MAIN =================
if __name__ == "__main__":
    threading.Thread(target=slm.warm_up, daemon=True).start()   # preload model
    threading.Thread(target=setup_tray, daemon=True).start()
    create_window()
