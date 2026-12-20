"""
tasks_module.py — Temporary modular task-assignment add-on for OCS Master.

Features:
- Admin panel (/admin/tasks), protected by APP_PASSWORD (mail_login_required):
  - Add / delete people (one personal access key per person: OCS-XXXX-XXXX).
  - Each individual task ALSO gets its own task-specific key (TSK-XXXX-XXXX)
    that opens ONLY that task and is immediately revoked if that task is deleted.
  - Delete any individual task anytime without deleting the person.
  - Control task scope per assignment:
      * "Find HR Contact (SignalHire/Apollo) + Call & Mail"
      * "HR Details Provided — Call & Mail Only" (with HR Name/Phone/Email
        shared directly by the admin).
  - Existing sheet contacts for companies picked from sheets are shown as
    reference-only with a clear warning that they may be outdated/incorrect
    (not blindly auto-filled into the submission/email fields unless chosen).
  - Email access keys + direct links + tasks via IITD Roundcube (no recruiter CC/BCC).
  - Send per-person or bulk reminder emails for pending/incomplete tasks.
  - Review submissions, see red "Needs Help" flags, and reply directly in-portal.
- Assignee portal (/tasks, /tasks/portal, /tasks/item/<task_id>):
  - Public entry unlocked via EITHER a Personal Key (OCS-XXXX-XXXX -> all tasks
    for that person) OR a Task Key (TSK-XXXX-XXXX -> that single task only).
  - Predefined two-part pitching workflow per company + Part 3 Difficulty /
    Message Admin thread.

Temporary toggle:
- Set env var ENABLE_TASKS=0 to hide/disable all task routes without deleting
  any files.
"""

import os
import secrets
from datetime import datetime, timedelta, timezone
from html import escape

import csv
import io

from flask import request, redirect, url_for, session, Response

import ocs_logic as L
from sheets_backend import load_workbook


# =====================================================================
# CONFIG & CONSTANTS
# =====================================================================

TASKS_ENABLED = os.environ.get("ENABLE_TASKS", "1").strip().lower() not in {
    "0",
    "false",
    "no",
    "off",
}

TASKS_SPREADSHEET_KEY = (os.environ.get("TASKS_SPREADSHEET_KEY") or "").strip()

TRACKER_SHEET = "Task Tracker"
ASSIGNEES_SHEET = "Task Assignees"
ASSIGNMENTS_SHEET = "Task Assignments"

TRACKER_HEADERS = [
    "Person Name",
    "Person Email",
    "Company Name",
    "Source Sheet",
    "Task Scope",
    "Deadline",
    "Status",
    "Call Status",
    "Mail Sent",
    "Mail Sent At",
    "HR Contact Name",
    "HR Phone",
    "HR Email",
    "Help Needed",
    "Notes & Follow-ups",
    "Task Key",
    "Last Updated",
]

ASSIGNEE_HEADERS = [
    "Person ID",
    "Name",
    "Email",
    "Access Key",
    "Status",
    "Created At",
    "Last Reminded At",
]

ASSIGNMENT_HEADERS = [
    "Task ID",
    "Task Key",
    "Person ID",
    "Person Name",
    "Person Email",
    "Company Name",
    "Source Sheet",
    "Task Scope",
    "Sheet Reference Contacts",
    "Initial HR Contacts",
    "Admin Instructions",
    "Deadline",
    "Task Status",
    "HR Contact Name",
    "HR Phone",
    "HR Email",
    "Call Status",
    "Call Notes & Follow-ups",
    "Mail Sent",
    "Mail Sent At",
    "Mail Sent To",
    "Mail CC",
    "Mail BCC",
    "Brochure Attached",
    "Help Requested",
    "Communication / Blockers",
    "Created At",
    "Last Updated",
]

TASK_SCOPES = [
    "Find HR Contact (SignalHire/Apollo) + Call & Mail",
    "HR Details Provided — Call & Mail Only",
]

TASK_STATUSES = [
    "Pending",
    "In Progress",
    "Completed",
]

CALL_STATUSES = [
    "Not Called",
    "Contact Not Found",
    "Called - No Answer",
    "Called - Callback Requested",
    "Spoke to HR - Interested",
    "Spoke to HR - Not Hiring",
    "Skipped Call - Direct Email",
]

KEY_ALPHABET = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"
IST = timezone(timedelta(hours=5, minutes=30))


# =====================================================================
# HELPERS
# =====================================================================

def _now_ist():
    return datetime.now(IST).strftime("%Y-%m-%d %H:%M")


def _today_ist():
    return datetime.now(IST).strftime("%Y-%m-%d")


DATE_INPUT_STYLE = (
    "width:100%;padding:11px;border:1px solid var(--line);"
    "border-radius:8px;font-size:16px;margin-top:4px;background:#fff;"
)


def _is_overdue(deadline, task_status):
    d = L.clean(deadline)
    if not d or (task_status or "").strip().lower() == "completed":
        return False
    return len(d) >= 10 and d[:10] < _today_ist()


def _apply_reminder_deadline(ws_t, cols_t, pending_tasks, reminder_deadline, overwrite=False):
    """
    If reminder_deadline is provided, set it on pending tasks that do not yet
    have a deadline (or on all pending tasks if overwrite=True). Updates both
    the in-memory task dicts (for the reminder email) and the worksheet.
    Returns count of tasks whose deadline was updated.
    """
    d = L.clean(reminder_deadline)
    if not d:
        return 0
    now = _now_ist()
    updated = 0
    for t in pending_tasks:
        existing = L.clean(t.get("Deadline"))
        if not existing or overwrite:
            t["Deadline"] = d
            _write_row_dict(
                ws_t,
                cols_t,
                t["_row"],
                {"Deadline": d, "Last Updated": now},
            )
            updated += 1
    return updated


def _deadline_badge(deadline, task_status=""):
    d = L.clean(deadline)
    if not d:
        return ""
    if _is_overdue(d, task_status):
        return f"<span class='tag fail'>Overdue: {escape(d)}</span>"
    return f"<span class='tag'>Due: {escape(d)}</span>"


def _new_id(prefix):
    return f"{prefix}-{secrets.token_hex(4).upper()}"


def _new_key(prefix, existing_keys):
    for _ in range(50):
        part1 = "".join(secrets.choice(KEY_ALPHABET) for _ in range(4))
        part2 = "".join(secrets.choice(KEY_ALPHABET) for _ in range(4))
        key = f"{prefix}-{part1}-{part2}"
        if key not in existing_keys:
            return key
    return f"{prefix}-{secrets.token_hex(4).upper()}"


def _new_access_key(existing_keys):
    return _new_key("OCS", existing_keys)


def _new_task_key(existing_keys):
    return _new_key("TSK", existing_keys)


def _ensure_sheet(wb, sheet_name, headers):
    """Get or create a worksheet and ensure all expected headers exist."""
    ws = None
    wanted = sheet_name.strip().lower()
    for name in wb.sheetnames:
        if str(name).strip().lower() == wanted:
            ws = wb[name]
            break

    if ws is None:
        ws = wb.create_sheet(sheet_name)

    cols = {}
    for h in headers:
        found = None
        for c in range(1, ws.max_column + 1):
            val = L.clean(ws.cell(row=1, column=c).value)
            if val.lower() == h.lower():
                found = c
                break
        if found is None:
            found = ws.max_column + 1 if ws.max_column >= 1 else 1
            if ws.max_row == 0 or (
                ws.max_column == 1
                and not L.clean(ws.cell(row=1, column=1).value)
                and not cols
            ):
                found = 1
            elif found <= max(cols.values(), default=0):
                found = max(cols.values()) + 1
            ws.cell(row=1, column=found).value = h
        cols[h] = found

    return ws, cols


def _read_row_dict(ws, cols, row_idx):
    data = {"_row": row_idx}
    for h, col in cols.items():
        data[h] = L.clean(ws.cell(row=row_idx, column=col).value)
    return data


def _write_row_dict(ws, cols, row_idx, values):
    for h, val in values.items():
        if h in cols:
            ws.cell(row=row_idx, column=cols[h]).value = val


def _load_assignees(wb):
    ws, cols = _ensure_sheet(wb, ASSIGNEES_SHEET, ASSIGNEE_HEADERS)
    people = []
    for r in range(2, ws.max_row + 1):
        rec = _read_row_dict(ws, cols, r)
        if not rec["Person ID"] and not rec["Email"]:
            continue
        people.append(rec)
    return ws, cols, people


def _load_assignments(wb):
    ws, cols = _ensure_sheet(wb, ASSIGNMENTS_SHEET, ASSIGNMENT_HEADERS)
    tasks = []
    for r in range(2, ws.max_row + 1):
        rec = _read_row_dict(ws, cols, r)
        if not rec["Task ID"] and not rec["Company Name"]:
            continue
        tasks.append(rec)
    return ws, cols, tasks


def _sync_tracker_sheet(wb):
    """
    Rebuild the clean, human-readable 'Task Tracker' tab from active tasks in
    'Task Assignments' so the standalone Google Sheet always reflects live
    assignments, deadlines, statuses, HR details, and mail status without
    showing deleted rows.
    """
    _, _, all_tasks = _load_assignments(wb)
    active = _active_tasks(all_tasks)

    # Sort cleanly: Needs Help first, then Person Name, then Deadline, then Company
    active = sorted(
        active,
        key=lambda t: (
            0 if t.get("Help Requested", "").lower() == "yes" else 1,
            (t.get("Person Name") or "").lower(),
            t.get("Deadline") or "9999-99-99",
            (t.get("Company Name") or "").lower(),
        ),
    )

    ws, cols = _ensure_sheet(wb, TRACKER_SHEET, TRACKER_HEADERS)
    prev_max_row = ws.max_row

    # Write header row cleanly
    for idx, h in enumerate(TRACKER_HEADERS, 1):
        ws.cell(row=1, column=idx).value = h

    # Write live active rows
    for row_idx, t in enumerate(active, start=2):
        due = L.clean(t.get("Deadline"))
        status = t.get("Task Status") or "Pending"
        if due and _is_overdue(due, status):
            due_display = f"{due} (OVERDUE)"
        else:
            due_display = due

        row_vals = [
            t.get("Person Name") or "",
            t.get("Person Email") or "",
            t.get("Company Name") or "",
            t.get("Source Sheet") or "Custom",
            t.get("Task Scope") or TASK_SCOPES[0],
            due_display,
            status,
            t.get("Call Status") or "Not Called",
            t.get("Mail Sent") or "No",
            t.get("Mail Sent At") or "",
            t.get("HR Contact Name") or "",
            t.get("HR Phone") or "",
            t.get("HR Email") or "",
            t.get("Help Requested") or "No",
            t.get("Call Notes & Follow-ups") or "",
            t.get("Task Key") or "",
            t.get("Last Updated") or t.get("Created At") or "",
        ]
        for col_idx, val in enumerate(row_vals, 1):
            ws.cell(row=row_idx, column=col_idx).value = val

    # Clear any leftover trailing rows if tasks were deleted
    last_written = len(active) + 1
    if prev_max_row > last_written:
        width = max(len(TRACKER_HEADERS), ws.max_column)
        for r in range(last_written + 1, prev_max_row + 1):
            for c in range(1, width + 1):
                ws.cell(row=r, column=c).value = ""

    return active


def _active_assignees(people):
    return [p for p in people if p.get("Status", "").lower() == "active"]


def _active_tasks(tasks):
    return [t for t in tasks if t.get("Task Status", "").lower() != "deleted"]


def _find_person_by_key(people, raw_key):
    target = L.clean(raw_key).upper()
    if not target:
        return None
    for p in _active_assignees(people):
        if p.get("Access Key", "").strip().upper() == target:
            return p
    return None


def _find_task_by_key(tasks, people, raw_key):
    """
    Find an active task by its task-specific key (TSK-XXXX-XXXX).
    Also ensures the assigned person is still active.
    """
    target = L.clean(raw_key).upper()
    if not target:
        return None, None
    active_by_id = {p["Person ID"]: p for p in _active_assignees(people)}
    for t in _active_tasks(tasks):
        if t.get("Task Key", "").strip().upper() == target:
            person = active_by_id.get(t.get("Person ID"))
            if person:
                return t, person
    return None, None


def _find_person_by_id(people, person_id):
    for p in people:
        if p.get("Person ID") == person_id:
            return p
    return None


def _resolve_brochure_path(configured_path):
    if configured_path and os.path.isfile(configured_path):
        return configured_path
    default_local = os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        "Mechanical Department Brochure.pdf",
    )
    if os.path.isfile(default_local):
        return default_local
    return None


def _format_initial_contacts(contacts_list):
    """Build a compact readable summary of existing sheet HR contacts."""
    parts = []
    names = []
    phones = []
    emails = []
    for c in contacts_list or []:
        n = L.clean(c.get("name"))
        p = L.clean(c.get("phone"))
        e = L.clean(c.get("email"))
        bits = [b for b in (n, p, e) if b]
        if bits:
            parts.append(" | ".join(bits))
        if n and n not in names:
            names.append(n)
        if p and p not in phones:
            phones.append(p)
        for em in L.emails_in(e):
            if em.lower() not in {x.lower() for x in emails}:
                emails.append(em)
    return {
        "summary": "; ".join(parts),
        "hr_name": ", ".join(names),
        "hr_phone": ", ".join(phones),
        "hr_email": ", ".join(emails),
    }


def _parse_custom_company_lines(raw_text, default_hr_name="", default_hr_phone="", default_hr_email=""):
    """
    Parse custom company lines. Each line can be either:
      - Company Name
      - Company Name | HR Name | HR Phone | HR Email
    If a line has no pipe-separated HR details and default_hr_* values were
    provided in the quick HR fields, those defaults are attached.
    """
    parsed = []
    lines = [L.clean(line) for line in (raw_text or "").splitlines() if L.clean(line)]
    for line in lines:
        parts = [L.clean(p) for p in line.split("|")]
        comp_name = parts[0]
        if not comp_name:
            continue
        hr_name = parts[1] if len(parts) > 1 and parts[1] else L.clean(default_hr_name)
        hr_phone = parts[2] if len(parts) > 2 and parts[2] else L.clean(default_hr_phone)
        hr_email = parts[3] if len(parts) > 3 and parts[3] else L.clean(default_hr_email)
        bits = [b for b in (hr_name, hr_phone, hr_email) if b]
        parsed.append({
            "company": comp_name,
            "hr_name": hr_name,
            "hr_phone": hr_phone,
            "hr_email": hr_email,
            "summary": " | ".join(bits),
        })
    return parsed


def _send_key_email(
    password,
    person,
    portal_url,
    assigned_tasks=None,
    instructions="",
    task_scope="",
):
    """
    Send the personal access key & assigned task details (including each task's
    individual Task Key & direct link) from the admin's IITD Roundcube mailbox
    directly to the assignee (NO recruiter CC/BCC).
    """
    name = person.get("Name") or "Team Member"
    email_addr = person.get("Email")
    access_key = person.get("Access Key")

    lines = [
        f"Hi {name},",
        "",
        "I have assigned you the following company pitching task(s) on the portal.",
        "",
        f"Your Personal Key (opens all your tasks): {access_key}",
        f"All Tasks Portal Link: {portal_url}",
        "",
    ]

    if task_scope:
        lines.append(f"Task Scope: {task_scope}")
        lines.append("")

    if assigned_tasks:
        lines.append("Assigned Companies & Task-Specific Keys:")
        for idx, item in enumerate(assigned_tasks, 1):
            if isinstance(item, dict):
                comp = item.get("company", "")
                tkey = item.get("task_key", "")
                turl = item.get("task_url", "")
                due = L.clean(item.get("deadline", ""))
                due_part = f"  |  Due: {due}" if due else ""
                if tkey:
                    lines.append(f"  {idx}. {comp}{due_part}  |  Task Key: {tkey}")
                    if turl:
                        lines.append(f"     Direct link: {turl}")
                else:
                    lines.append(f"  {idx}. {comp}{due_part}")
            else:
                lines.append(f"  {idx}. {item}")
        lines.append("")

    if instructions:
        lines.append(f"Instructions: {instructions}")
        lines.append("")

    lines.extend([
        "What you need to do for each company:",
        "1. If HR details are not already provided, find them (e.g., via SignalHire / Apollo.io / LinkedIn). Note: if any existing sheet contacts are shown for reference, please verify them as they may be outdated or incorrect.",
        "2. Reach out by phone, log your call status & follow-up updates, and send the official OCS hiring invitation email from the task page (either after calling, or directly if you cannot find a phone number). Keep your own email in CC or BCC as prompted.",
        "3. If you face any difficulty or blocker on a company, use the 'Message Admin / Report Difficulty' box right inside the task page.",
        "",
        "You can re-open your task(s) anytime using either your Personal Key or the Task Key to add follow-up details or update status.",
        "",
        "Regards,",
        "Aman Prajapati",
        "NTM, PG Mech",
    ])

    subject = "Pitching Tasks & Access Key — Aman Prajapati (NTM, PG Mech)"
    body = "\n".join(lines)

    L.send_one_via_roundcube(
        password=password,
        recipients=[email_addr],
        company="",
        subject=subject,
        body=body,
        brochure_path=None,
        cc_list=[],
        bcc_list=[],
    )


def _send_reminder_email(
    password,
    person,
    portal_url,
    pending_tasks,
    custom_note="",
):
    """
    Send a reminder email to an assignee listing their open/incomplete tasks
    (with each task's key) and asking them to update status or report difficulties.
    """
    name = person.get("Name") or "Team Member"
    email_addr = person.get("Email")
    access_key = person.get("Access Key")

    lines = [
        f"Hi {name},",
        "",
        "Just a gentle reminder to complete your pending pitching task(s) and update their latest status on the portal.",
        "",
    ]

    if custom_note:
        lines.append(f"Note from Admin: {custom_note}")
        lines.append("")

    lines.append(f"Pending Companies ({len(pending_tasks)}):")
    for idx, t in enumerate(pending_tasks, 1):
        t_stat = t.get("Task Status") or "Pending"
        c_stat = t.get("Call Status") or "Not Called"
        m_stat = "Mailed" if t.get("Mail Sent", "").upper().startswith("SENT") else "Not Mailed"
        tkey = t.get("Task Key") or ""
        due = L.clean(t.get("Deadline"))
        due_part = ""
        if due:
            due_part = f" | OVERDUE ({due})" if _is_overdue(due, t_stat) else f" | Due: {due}"
        key_part = f" | Key: {tkey}" if tkey else ""
        lines.append(f"  {idx}. {t['Company Name']} — [{t_stat} | {c_stat} | {m_stat}]{due_part}{key_part}")

    lines.extend([
        "",
        f"Your Personal Key: {access_key}",
        f"Direct Portal Link: {portal_url}",
        "",
        "If you are stuck or unable to find a contact for any company, please flag it using the 'Report Difficulty / Message Admin' box inside that task so we can help.",
        "",
        "Regards,",
        "Aman Prajapati",
        "NTM, PG Mech",
    ])

    subject = f"Reminder: Pending Pitching Tasks ({len(pending_tasks)}) — Aman Prajapati (NTM, PG Mech)"
    body = "\n".join(lines)

    L.send_one_via_roundcube(
        password=password,
        recipients=[email_addr],
        company="",
        subject=subject,
        body=body,
        brochure_path=None,
        cc_list=[],
        bcc_list=[],
    )


def _send_admin_reply_email(password, person, task, reply_text, task_url):
    """Email the assignee when the admin replies to their difficulty/question."""
    name = person.get("Name") or "Team Member"
    email_addr = person.get("Email")
    tkey = task.get("Task Key") or person.get("Access Key")
    lines = [
        f"Hi {name},",
        "",
        f"Here is an update regarding your task for {task['Company Name']}:",
        "",
        reply_text,
        "",
        f"Open Task: {task_url}",
        f"Task Key: {tkey}",
        "",
        "Regards,",
        "Aman Prajapati",
        "NTM, PG Mech",
    ]
    L.send_one_via_roundcube(
        password=password,
        recipients=[email_addr],
        company="",
        subject=f"Task Update: {task['Company Name']} — Aman Prajapati (NTM, PG Mech)",
        body="\n".join(lines),
        brochure_path=None,
        cc_list=[],
        bcc_list=[],
    )


def _send_help_alert_to_admin(password, person, task, message_text, admin_url):
    """Best-effort email alert to admin (FROM_ADDR) when an assignee reports a difficulty."""
    lines = [
        f"{person.get('Name')} ({person.get('Email')}) reported a difficulty / sent a message on the Task Portal:",
        "",
        f"Company: {task['Company Name']}",
        f"Task Status: {task.get('Task Status') or 'Pending'} | Call Status: {task.get('Call Status') or 'Not Called'}",
        "",
        "Message:",
        message_text,
        "",
        f"Review & reply in Task Manager: {admin_url}",
    ]
    L.send_one_via_roundcube(
        password=password,
        recipients=[L.FROM_ADDR],
        company="",
        subject=f"[Task Help] {person.get('Name')} — {task['Company Name']}",
        body="\n".join(lines),
        brochure_path=None,
        cc_list=[],
        bcc_list=[],
    )


def _status_badge(status):
    s = (status or "").strip().lower()
    cls = "sent" if s in {"completed", "sent"} else ""
    return f"<span class='tag {cls}'>{escape(status or 'Pending')}</span>"


def _scope_options_html(selected=None):
    return "".join(
        f"<option value='{escape(opt)}' {'selected' if opt == selected else ''}>{escape(opt)}</option>"
        for opt in TASK_SCOPES
    )


def _render_thread_html(thread_text):
    if not thread_text:
        return "<p class='muted' style='margin:4px 0;'>No messages yet.</p>"
    lines_html = ""
    for line in thread_text.splitlines():
        if not line.strip():
            continue
        is_admin = "] Admin:" in line
        bg = "#eef4ff" if is_admin else "#fff8e1"
        border = "#c7dafc" if is_admin else "#ffe08a"
        lines_html += (
            f"<div style='background:{bg};border:1px solid {border};"
            f"border-radius:6px;padding:7px 9px;margin-bottom:6px;font-size:13px;'>"
            f"{escape(line)}</div>"
        )
    return lines_html


# =====================================================================
# ROUTE REGISTRATION
# =====================================================================

def register_task_routes(
    app,
    *,
    page,
    get_wb,
    mail_login_required,
    resolve_pw,
    password_field,
    brochure_path,
):
    """Attach admin and assignee task routes to the Flask app."""

    if not TASKS_ENABLED:
        return

    def _get_tasks_wb():
        """
        Use the standalone TASKS_SPREADSHEET_KEY Google Sheet if configured;
        otherwise fall back to the main app workbook.
        """
        key = (os.environ.get("TASKS_SPREADSHEET_KEY") or TASKS_SPREADSHEET_KEY).strip()
        if key:
            return load_workbook(key)
        return get_wb()

    def _save_tasks_wb(wb):
        """Sync the clean live Task Tracker tab and save the tasks workbook."""
        _sync_tracker_sheet(wb)
        wb.save()

    def _tasks_sheet_url():
        key = (os.environ.get("TASKS_SPREADSHEET_KEY") or TASKS_SPREADSHEET_KEY).strip()
        if not key:
            key = (os.environ.get("SPREADSHEET_KEY") or "").strip()
        if key:
            return f"https://docs.google.com/spreadsheets/d/{key}/edit"
        return ""

    # -----------------------------------------------------------------
    # INTERNAL HELPER: CURRENT ASSIGNEE CONTEXT FROM SESSION
    # Supports both Personal Key (all tasks) and Task Key (single task)
    # -----------------------------------------------------------------

    def _clear_task_session():
        session.pop("task_access_key", None)
        session.pop("task_person_id", None)
        session.pop("task_key_mode", None)
        session.pop("task_only_id", None)

    def _get_session_context(wb):
        """
        Returns (person, mode, only_task_id) or (None, None, None).
        mode is 'person' (personal key) or 'task' (task-specific key).
        Re-validates against live sheet data so deleting a person OR deleting
        a task immediately revokes the corresponding key.
        """
        key = session.get("task_access_key")
        if not key:
            return None, None, None

        _, _, people = _load_assignees(wb)
        mode = session.get("task_key_mode") or "person"

        if mode == "task":
            _, _, all_tasks = _load_assignments(wb)
            task, person = _find_task_by_key(all_tasks, people, key)
            if not task or not person:
                _clear_task_session()
                return None, None, None
            return person, "task", task["Task ID"]

        person = _find_person_by_key(people, key)
        if not person:
            _clear_task_session()
            return None, None, None
        return person, "person", None

    # =================================================================
    # ADMIN: TASK MANAGER DASHBOARD (APP_PASSWORD PROTECTED)
    # =================================================================

    @app.route("/admin/tasks", methods=["GET"])
    @mail_login_required
    def admin_tasks_dashboard():
        flash_msg = request.args.get("msg") or None
        filter_person = (request.args.get("person") or "").strip()
        filter_status = (request.args.get("status") or "").strip()

        try:
            wb = _get_tasks_wb()
            _, _, people = _load_assignees(wb)
            _, _, all_tasks = _load_assignments(wb)
            _save_tasks_wb(wb)
        except Exception as exc:
            return page(
                f"""
                <div class="card">
                  <h2>Task Manager Error</h2>
                  <div class="error-box">{escape(str(exc))}</div>
                  <a class="btn secondary" href="{url_for('mail_dashboard')}">
                    Back to Mail dashboard
                  </a>
                </div>
                """
            )

        active_people = _active_assignees(people)
        active_tasks = _active_tasks(all_tasks)

        total_tasks = len(active_tasks)
        completed_tasks = sum(
            1 for t in active_tasks if t.get("Task Status", "").lower() == "completed"
        )
        mailed_tasks = sum(
            1 for t in active_tasks if t.get("Mail Sent", "").upper().startswith("SENT")
        )
        help_tasks = sum(
            1 for t in active_tasks if t.get("Help Requested", "").lower() == "yes"
        )
        pending_tasks = total_tasks - completed_tasks

        # Build per-person task counts
        counts = {}
        for t in active_tasks:
            pid = t.get("Person ID", "")
            c = counts.setdefault(pid, {"total": 0, "done": 0, "mailed": 0, "help": 0})
            c["total"] += 1
            if t.get("Task Status", "").lower() == "completed":
                c["done"] += 1
            if t.get("Mail Sent", "").upper().startswith("SENT"):
                c["mailed"] += 1
            if t.get("Help Requested", "").lower() == "yes":
                c["help"] += 1

        # Render active people cards
        people_html = ""
        if not active_people:
            people_html = "<p class='muted'>No people added yet. Add someone above to generate their personal access key.</p>"
        else:
            for p in active_people:
                pid = p["Person ID"]
                st = counts.get(pid, {"total": 0, "done": 0, "mailed": 0, "help": 0})
                portal_link = url_for(
                    "task_portal_entry",
                    key=p["Access Key"],
                    _external=True,
                )
                reminded_str = (
                    f" · Last reminded: {escape(p['Last Reminded At'])}"
                    if p.get("Last Reminded At")
                    else ""
                )
                help_pill = (
                    f"<span class='tag fail'>{st['help']} needs help</span>"
                    if st["help"] > 0
                    else ""
                )
                people_html += f"""
                <div style="border:1px solid var(--line);border-radius:8px;padding:12px;margin-bottom:10px;">
                  <div>
                    <strong>{escape(p['Name'])}</strong>
                    <div class="muted">{escape(p['Email'])}{reminded_str}</div>
                    <div style="margin-top:4px;font-size:13px;">
                      Personal Key: <code>{escape(p['Access Key'])}</code>
                      <span class="tag">{st['done']}/{st['total']} done</span>
                      <span class="tag sent">{st['mailed']} mailed</span>
                      {help_pill}
                    </div>
                  </div>
                  <div class="row" style="margin-top:8px;flex-wrap:wrap;">
                    <a class="btn" style="text-align:center;font-size:14px;padding:9px 10px;"
                       href="{url_for('admin_assign_tasks_view', person_id=pid)}">
                      Assign Tasks
                    </a>
                    <button type="button" class="secondary" style="font-size:14px;padding:9px 10px;"
                            onclick="navigator.clipboard.writeText('{escape(portal_link)}');this.textContent='Link Copied ✓';setTimeout(()=>this.textContent='Copy Portal Link',1800);">
                      Copy Portal Link
                    </button>
                  </div>
                  <div class="row" style="margin-top:4px;flex-wrap:wrap;">
                    <form method="post" action="{url_for('admin_resend_key', person_id=pid)}" style="margin:0;">
                      {password_field()}
                      <button type="submit" class="secondary" style="font-size:13px;padding:8px 10px;">
                        Email Key &amp; Tasks
                      </button>
                    </form>
                    <form method="post" action="{url_for('admin_delete_person', person_id=pid)}"
                          onsubmit="return confirm('Delete {escape(p['Name'])}? Their personal key and all task keys will stop working immediately.');"
                          style="margin:0;">
                      <button type="submit" class="danger" style="font-size:13px;padding:8px 10px;">
                        Delete Person
                      </button>
                    </form>
                  </div>
                  <details style="margin-top:8px;border-top:1px solid var(--line);padding-top:6px;">
                    <summary style="cursor:pointer;font-size:13px;font-weight:600;color:var(--accent);">
                      Send Reminder Mail (Optionally Set Deadline)
                    </summary>
                    <form method="post" action="{url_for('admin_remind_person', person_id=pid)}" style="margin-top:6px;">
                      <label>Set Deadline for Pending Tasks Without One (optional)</label>
                      <input type="date" name="reminder_deadline" style="{DATE_INPUT_STYLE}">
                      <label style="display:flex;align-items:center;margin-top:6px;color:var(--fg);">
                        <input type="checkbox" name="overwrite_deadline" value="1">
                        Also overwrite existing deadlines on their pending tasks
                      </label>
                      <label>Optional Note</label>
                      <input type="text" name="custom_note" placeholder="e.g. Please update all statuses by 8 PM">
                      {password_field()}
                      <button type="submit" class="secondary" style="font-size:13px;padding:8px 10px;">
                        Send Reminder Mail
                      </button>
                    </form>
                  </details>
                </div>
                """

        # Filter tasks for review table
        filtered = active_tasks
        if filter_person:
            filtered = [t for t in filtered if t.get("Person ID") == filter_person]
        if filter_status == "__help__":
            filtered = [
                t for t in filtered
                if t.get("Help Requested", "").lower() == "yes"
            ]
        elif filter_status:
            filtered = [
                t for t in filtered
                if t.get("Task Status", "").lower() == filter_status.lower()
            ]

        # Sort: Needs Help first, then most recently updated
        filtered = sorted(
            filtered,
            key=lambda x: (
                1 if x.get("Help Requested", "").lower() == "yes" else 0,
                x.get("Last Updated") or x.get("Created At") or "",
            ),
            reverse=True,
        )

        person_options = "<option value=''>All people</option>" + "".join(
            f"<option value='{escape(p['Person ID'])}' {'selected' if p['Person ID'] == filter_person else ''}>"
            f"{escape(p['Name'])} ({escape(p['Email'])})</option>"
            for p in active_people
        )
        status_options = (
            "<option value=''>All statuses</option>"
            f"<option value='__help__' {'selected' if filter_status == '__help__' else ''}>Needs Help / Blocked</option>"
            + "".join(
                f"<option value='{escape(s)}' {'selected' if s.lower() == filter_status.lower() else ''}>"
                f"{escape(s)}</option>"
                for s in TASK_STATUSES
            )
        )

        submissions_html = ""
        if not filtered:
            submissions_html = "<p class='muted'>No assigned tasks match the current filter.</p>"
        else:
            for t in filtered:
                mail_badge = (
                    "<span class='tag sent'>Mailed ✓</span>"
                    if t.get("Mail Sent", "").upper().startswith("SENT")
                    else "<span class='tag'>Not Mailed</span>"
                )
                needs_help = t.get("Help Requested", "").lower() == "yes"
                help_badge = (
                    "<span class='tag fail'>Needs Help</span>" if needs_help else ""
                )
                tkey = t.get("Task Key") or ""
                task_link = (
                    url_for("task_portal_entry", key=tkey, _external=True)
                    if tkey
                    else ""
                )
                notes_preview = escape(t.get("Call Notes & Follow-ups") or "—").replace("\n", "<br>")
                cur_status = t.get("Task Status") or "Pending"
                task_status_opts = "".join(
                    f"<option value='{escape(s)}' {'selected' if s == cur_status else ''}>{escape(s)}</option>"
                    for s in TASK_STATUSES
                )
                thread_html = _render_thread_html(t.get("Communication / Blockers") or "")
                sheet_ref = t.get("Sheet Reference Contacts") or ""

                submissions_html += f"""
                <div style="border:1px solid var(--line);border-radius:10px;background:#fff;margin-bottom:10px;padding:12px;">
                  <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px;flex-wrap:wrap;">
                    <div>
                      <strong>{escape(t['Company Name'])}</strong>
                      <div class="muted">
                        Assigned to: {escape(t['Person Name'])} ({escape(t['Person Email'])})
                      </div>
                      <div style="margin-top:4px;font-size:13px;">
                        {f"Task Key: <code>{escape(tkey)}</code> " if tkey else ""}
                        {_status_badge(t.get('Task Status'))}
                        {_deadline_badge(t.get('Deadline'), t.get('Task Status'))}
                        <span class="tag">{escape(t.get('Call Status') or 'Not Called')}</span>
                        {mail_badge}
                        {help_badge}
                      </div>
                    </div>
                  </div>

                  <div class="row" style="margin-top:8px;flex-wrap:wrap;">
                    {f'''
                    <button type="button" class="secondary" style="font-size:13px;padding:7px 10px;"
                            onclick="navigator.clipboard.writeText('{escape(task_link)}');this.textContent='Task Link Copied ✓';setTimeout(()=>this.textContent='Copy Task Link',1800);">
                      Copy Task Link
                    </button>
                    ''' if task_link else ''}
                    <form method="post" action="{url_for('admin_delete_task', task_id=t['Task ID'])}"
                          onsubmit="return confirm('Delete task for {escape(t['Company Name'])}? Its Task Key will stop working immediately.');"
                          style="margin:0;">
                      <button type="submit" class="danger" style="font-size:13px;padding:7px 10px;">
                        Delete Task
                      </button>
                    </form>
                  </div>

                  <details style="margin-top:10px;border-top:1px solid var(--line);padding-top:8px;" {'open' if needs_help else ''}>
                    <summary style="cursor:pointer;font-size:13px;font-weight:600;color:var(--accent);">
                      View Submission Details &amp; Messages
                    </summary>
                    <div style="font-size:14px;margin-top:8px;">
                      <p style="margin:6px 0;"><strong>Scope:</strong> {escape(t.get('Task Scope') or TASK_SCOPES[0])}</p>
                      <p style="margin:6px 0;"><strong>Deadline:</strong> {escape(t.get('Deadline') or 'Not set')}</p>
                      <p style="margin:6px 0;"><strong>Source:</strong> {escape(t.get('Source Sheet') or 'Custom')}</p>
                      {f"<p class='muted' style='margin:6px 0;'><strong>Sheet Reference Contacts (unverified):</strong> {escape(sheet_ref)}</p>" if sheet_ref else ""}
                      <p style="margin:6px 0;"><strong>HR Contact Name:</strong> {escape(t.get('HR Contact Name') or '—')}</p>
                      <p style="margin:6px 0;"><strong>HR Phone:</strong> {escape(t.get('HR Phone') or '—')}</p>
                      <p style="margin:6px 0;"><strong>HR Email:</strong> {escape(t.get('HR Email') or '—')}</p>
                      <p style="margin:6px 0;"><strong>Notes &amp; Follow-ups:</strong><br>{notes_preview}</p>
                      <p style="margin:6px 0;"><strong>Mail Details:</strong>
                        {escape(t.get('Mail Sent') or 'Not Sent')}
                        {(' at ' + escape(t['Mail Sent At'])) if t.get('Mail Sent At') else ''}
                        {(' | To: ' + escape(t['Mail Sent To'])) if t.get('Mail Sent To') else ''}
                        {(' | CC: ' + escape(t['Mail CC'])) if t.get('Mail CC') else ''}
                        {(' | BCC: ' + escape(t['Mail BCC'])) if t.get('Mail BCC') else ''}
                      </p>

                      <details style="margin-top:10px;padding-top:8px;border-top:1px solid var(--line);">
                        <summary style="cursor:pointer;font-size:13px;font-weight:600;color:var(--accent);">
                          Edit / Add Task Details (Saves Silently — No Email Sent)
                        </summary>
                        <form method="post" action="{url_for('admin_edit_task', task_id=t['Task ID'])}" style="margin-top:6px;">
                          <div class="row">
                            <div>
                              <label>Task Scope</label>
                              <select name="task_scope">{_scope_options_html(t.get('Task Scope') or TASK_SCOPES[0])}</select>
                            </div>
                            <div>
                              <label>Task Status</label>
                              <select name="task_status">{task_status_opts}</select>
                            </div>
                          </div>
                          <label>Deadline (optional)</label>
                          <input type="date" name="deadline" value="{escape(t.get('Deadline') or '')}" style="{DATE_INPUT_STYLE}">
                          <label>Admin Instructions</label>
                          <input type="text" name="admin_instructions" value="{escape(t.get('Admin Instructions') or '')}"
                                 placeholder="Add or update instructions for the assignee...">
                          <label>HR Details Shared by Admin (summary shown at top of task)</label>
                          <input type="text" name="initial_hr_contacts" value="{escape(t.get('Initial HR Contacts') or '')}"
                                 placeholder="e.g. Priya Verma | +91 98XXXXXXXX | hr@company.com">
                          <label>HR Contact Name</label>
                          <input type="text" name="hr_name" value="{escape(t.get('HR Contact Name') or '')}">
                          <div class="row">
                            <div>
                              <label>HR Phone</label>
                              <input type="text" name="hr_phone" value="{escape(t.get('HR Phone') or '')}">
                            </div>
                            <div>
                              <label>HR Email</label>
                              <input type="text" name="hr_email" value="{escape(t.get('HR Email') or '')}">
                            </div>
                          </div>
                          <label>Append Admin Note to Follow-ups (optional, auto-timestamped)</label>
                          <textarea name="admin_note" rows="2" placeholder="Optional note to append without emailing..."></textarea>
                          <button type="submit" class="secondary" style="font-size:13px;padding:8px 10px;">
                            Save Changes (No Email)
                          </button>
                        </form>
                      </details>

                      <div style="margin-top:10px;padding-top:8px;border-top:1px solid var(--line);">
                        <strong>Communication / Blockers:</strong>
                        <div style="margin-top:6px;">{thread_html}</div>
                        <form method="post" action="{url_for('admin_reply_task', task_id=t['Task ID'])}" style="margin-top:6px;">
                          <label>Reply to {escape(t['Person Name'])}</label>
                          <textarea name="reply_text" rows="2"
                            placeholder="Share guidance, alternate HR details, or next steps..." required></textarea>
                          <label style="display:flex;align-items:center;margin-top:6px;color:var(--fg);">
                            <input type="checkbox" name="resolve_help" value="1" checked>
                            Mark help request as resolved
                          </label>
                          <label style="display:flex;align-items:center;margin-top:4px;color:var(--fg);">
                            <input type="checkbox" name="email_reply" value="1" checked>
                            Email this reply to {escape(t['Person Email'])}
                          </label>
                          {password_field()}
                          <button type="submit" class="secondary" style="font-size:13px;padding:8px 10px;">
                            Post Reply
                          </button>
                        </form>
                      </div>

                      <p class="muted" style="margin:8px 0 0;">Last updated: {escape(t.get('Last Updated') or t.get('Created At') or '—')}</p>
                    </div>
                  </details>
                </div>
                """

        help_summary_badge = (
            f"<span class='tag fail'>Needs Help: {help_tasks}</span>"
            if help_tasks > 0
            else "<span class='tag'>Needs Help: 0</span>"
        )

        return page(
            f"""
            <div class="card">
              <h2>Task Manager (Admin Only)</h2>
              <p class="muted" style="margin-top:0;">
                Live-updating tabs: <strong>{escape(TRACKER_SHEET)}</strong>,
                <strong>{escape(ASSIGNMENTS_SHEET)}</strong>, and
                <strong>{escape(ASSIGNEES_SHEET)}</strong>
                {' (Standalone Google Sheet ✓)' if (os.environ.get('TASKS_SPREADSHEET_KEY') or TASKS_SPREADSHEET_KEY).strip() else ' (using main Google Sheet — set TASKS_SPREADSHEET_KEY for a standalone sheet)'}.
              </p>
              <div style="display:flex;gap:8px;flex-wrap:wrap;margin-top:8px;">
                <span class="tag">People: {len(active_people)}</span>
                <span class="tag">Total Tasks: {total_tasks}</span>
                <span class="tag">Open: {pending_tasks}</span>
                <span class="tag sent">Mailed: {mailed_tasks}</span>
                <span class="tag sent">Completed: {completed_tasks}</span>
                {help_summary_badge}
              </div>
              <div class="row" style="margin-top:10px;flex-wrap:wrap;">
                {f'<a class="btn" style="text-align:center;font-size:14px;padding:9px 10px;" href="{escape(_tasks_sheet_url())}" target="_blank" rel="noopener">Open Live Task Sheet</a>' if _tasks_sheet_url() else ''}
                <a class="btn secondary" style="text-align:center;font-size:14px;padding:9px 10px;" href="{url_for('admin_export_tasks_csv')}">
                  Download Excel / CSV
                </a>
              </div>
              <a class="btn secondary" href="{url_for('mail_dashboard')}">
                Back to Mail dashboard
              </a>
            </div>

            <div class="card">
              <h2>Add Person &amp; Generate Personal Key</h2>
              <form method="post" action="{url_for('admin_add_person')}">
                <label>Person Name</label>
                <input type="text" name="name" placeholder="e.g. Rohan Sharma" required>

                <label>Person Email Address</label>
                <input type="text" name="email" placeholder="e.g. rohan@iitd.ac.in" required>

                <label>Task Scope (for any initial companies below)</label>
                <select name="task_scope">{_scope_options_html()}</select>

                <label>Optional: Initial Custom Companies (one per line — or use <code>Company | HR Name | HR Phone | HR Email</code>)</label>
                <textarea name="custom_companies" rows="3"
                  placeholder="Optional: Company A&#10;Company B | Priya Verma | +91 98XXXXXXXX | hr@companyb.com"></textarea>

                <label>Optional: Deadline (for initial companies)</label>
                <input type="date" name="deadline" style="{DATE_INPUT_STYLE}">

                <label>Optional: Instructions for these tasks</label>
                <input type="text" name="instructions" placeholder="e.g. Use SignalHire/Apollo to find HR, call first, then mail">

                <label style="display:flex;align-items:center;margin-top:12px;color:var(--fg);">
                  <input type="checkbox" name="send_email" value="1" checked>
                  Email their personal key, task keys &amp; links now from my IITD mail
                </label>

                {password_field()}

                <button type="submit">Add Person &amp; Generate Key</button>
              </form>
            </div>

            <div class="card">
              <h2>People &amp; Access Keys ({len(active_people)})</h2>
              {people_html}
              {f'''
              <details style="margin-top:10px;border-top:1px solid var(--line);padding-top:10px;">
                <summary style="cursor:pointer;font-weight:600;font-size:14px;color:var(--accent);">
                  Send Reminder Email to Everyone with Pending Tasks
                </summary>
                <form method="post" action="{url_for('admin_remind_all')}" style="margin-top:8px;">
                  <label>Set Deadline for Pending Tasks Without One (optional)</label>
                  <input type="date" name="reminder_deadline" style="{DATE_INPUT_STYLE}">
                  <label style="display:flex;align-items:center;margin-top:6px;color:var(--fg);">
                    <input type="checkbox" name="overwrite_deadline" value="1">
                    Also overwrite existing deadlines on pending tasks
                  </label>
                  <label>Optional Note (included in reminder mail)</label>
                  <input type="text" name="custom_note"
                         placeholder="e.g. Please update all company statuses by 8 PM today.">
                  {password_field()}
                  <button type="submit"
                          onclick="return confirm('Send a reminder email to every active person who has pending tasks?');">
                    Send Bulk Reminder Now
                  </button>
                </form>
              </details>
              ''' if active_people else ''}
            </div>

            <div class="card">
              <h2>Manage &amp; Review Tasks ({len(filtered)})</h2>
              <form method="get" action="{url_for('admin_tasks_dashboard')}">
                <div class="row">
                  <div>
                    <label>Filter by Person</label>
                    <select name="person">{person_options}</select>
                  </div>
                  <div>
                    <label>Filter by Status</label>
                    <select name="status">{status_options}</select>
                  </div>
                </div>
                <button type="submit" class="secondary">Apply Filter</button>
              </form>
              <div style="margin-top:12px;">
                {submissions_html}
              </div>
            </div>
            """,
            flash=flash_msg,
        )

    # -----------------------------------------------------------------
    # ADMIN: EXPORT LIVE TASK TRACKER AS CSV (OPENS IN EXCEL)
    # -----------------------------------------------------------------

    @app.route("/admin/tasks/export.csv", methods=["GET"])
    @mail_login_required
    def admin_export_tasks_csv():
        wb = _get_tasks_wb()
        active = _sync_tracker_sheet(wb)
        buf = io.StringIO()
        writer = csv.writer(buf)
        writer.writerow(TRACKER_HEADERS)
        for t in active:
            due = L.clean(t.get("Deadline"))
            status = t.get("Task Status") or "Pending"
            due_display = f"{due} (OVERDUE)" if (due and _is_overdue(due, status)) else due
            writer.writerow([
                t.get("Person Name") or "",
                t.get("Person Email") or "",
                t.get("Company Name") or "",
                t.get("Source Sheet") or "Custom",
                t.get("Task Scope") or TASK_SCOPES[0],
                due_display,
                status,
                t.get("Call Status") or "Not Called",
                t.get("Mail Sent") or "No",
                t.get("Mail Sent At") or "",
                t.get("HR Contact Name") or "",
                t.get("HR Phone") or "",
                t.get("HR Email") or "",
                t.get("Help Requested") or "No",
                t.get("Call Notes & Follow-ups") or "",
                t.get("Task Key") or "",
                t.get("Last Updated") or t.get("Created At") or "",
            ])
        csv_bytes = buf.getvalue().encode("utf-8-sig")
        return Response(
            csv_bytes,
            mimetype="text/csv; charset=utf-8",
            headers={
                "Content-Disposition": "attachment; filename=OCS_Task_Tracker.csv"
            },
        )

    # -----------------------------------------------------------------
    # ADMIN: ADD PERSON
    # -----------------------------------------------------------------

    @app.route("/admin/tasks/person/add", methods=["POST"])
    @mail_login_required
    def admin_add_person():
        name = L.clean(request.form.get("name"))
        raw_email = L.clean(request.form.get("email"))
        found_emails = L.emails_in(raw_email)
        task_scope = L.clean(request.form.get("task_scope")) or TASK_SCOPES[0]
        custom_raw = request.form.get("custom_companies") or ""
        deadline = L.clean(request.form.get("deadline"))
        instructions = L.clean(request.form.get("instructions"))
        send_email = bool(request.form.get("send_email"))

        if not name or not found_emails:
            return redirect(
                url_for(
                    "admin_tasks_dashboard",
                    msg="Please enter a valid name and email address.",
                )
            )

        email_addr = found_emails[0]

        try:
            wb = _get_tasks_wb()
            ws_p, cols_p, people = _load_assignees(wb)
            ws_t, cols_t, existing_tasks = _load_assignments(wb)

            for p in _active_assignees(people):
                if p["Email"].lower() == email_addr.lower():
                    return redirect(
                        url_for(
                            "admin_tasks_dashboard",
                            msg=f"{p['Name']} ({email_addr}) already has an active key: {p['Access Key']}.",
                        )
                    )

            existing_person_keys = {p.get("Access Key", "").upper() for p in people}
            existing_task_keys = {t.get("Task Key", "").upper() for t in existing_tasks}
            person_id = _new_id("PER")
            access_key = _new_access_key(existing_person_keys)
            now = _now_ist()

            new_person = {
                "Person ID": person_id,
                "Name": name,
                "Email": email_addr,
                "Access Key": access_key,
                "Status": "Active",
                "Created At": now,
                "Last Reminded At": "",
            }
            _write_row_dict(ws_p, cols_p, ws_p.max_row + 1, new_person)

            parsed_custom = _parse_custom_company_lines(custom_raw)
            assigned_items = []
            for item in parsed_custom:
                tkey = _new_task_key(existing_task_keys)
                existing_task_keys.add(tkey)
                task_row = {
                    "Task ID": _new_id("TSK"),
                    "Task Key": tkey,
                    "Person ID": person_id,
                    "Person Name": name,
                    "Person Email": email_addr,
                    "Company Name": item["company"],
                    "Source Sheet": "Custom",
                    "Task Scope": task_scope,
                    "Sheet Reference Contacts": "",
                    "Initial HR Contacts": item["summary"],
                    "Admin Instructions": instructions,
                    "Deadline": deadline,
                    "Task Status": "Pending",
                    "HR Contact Name": item["hr_name"],
                    "HR Phone": item["hr_phone"],
                    "HR Email": item["hr_email"],
                    "Call Status": "Not Called",
                    "Call Notes & Follow-ups": "",
                    "Mail Sent": "No",
                    "Mail Sent At": "",
                    "Mail Sent To": "",
                    "Mail CC": "",
                    "Mail BCC": "",
                    "Brochure Attached": "",
                    "Help Requested": "No",
                    "Communication / Blockers": "",
                    "Created At": now,
                    "Last Updated": now,
                }
                _write_row_dict(ws_t, cols_t, ws_t.max_row + 1, task_row)
                assigned_items.append({
                    "company": item["company"],
                    "task_key": tkey,
                    "task_url": url_for("task_portal_entry", key=tkey, _external=True),
                    "deadline": deadline,
                })

            _save_tasks_wb(wb)

            msg = f"Added {name} (Personal Key: {access_key})."
            if assigned_items:
                msg += f" Assigned {len(assigned_items)} task(s)."

            if send_email:
                pw = resolve_pw(request.form)
                if not pw:
                    msg += " Key email NOT sent (IITD mailbox password not set)."
                else:
                    portal_url = url_for(
                        "task_portal_entry",
                        key=access_key,
                        _external=True,
                    )
                    try:
                        _send_key_email(
                            password=pw,
                            person=new_person,
                            portal_url=portal_url,
                            assigned_tasks=assigned_items,
                            instructions=instructions,
                            task_scope=task_scope if assigned_items else "",
                        )
                        msg += f" Key emailed to {email_addr} ✓"
                    except Exception as mail_exc:
                        msg += f" Saved, but key email failed: {mail_exc}"

            return redirect(url_for("admin_tasks_dashboard", msg=msg))

        except Exception as exc:
            return redirect(
                url_for("admin_tasks_dashboard", msg=f"Error adding person: {exc}")
            )

    # -----------------------------------------------------------------
    # ADMIN: ASSIGN TASKS TO A PERSON
    # -----------------------------------------------------------------

    @app.route("/admin/tasks/assign/<person_id>", methods=["GET", "POST"])
    @mail_login_required
    def admin_assign_tasks_view(person_id):
        try:
            wb = _get_tasks_wb()
            _, _, people = _load_assignees(wb)
            person = _find_person_by_id(people, person_id)
            if not person or person.get("Status", "").lower() != "active":
                return redirect(
                    url_for("admin_tasks_dashboard", msg="Person not found or deleted.")
                )

            main_wb = _get_tasks_wb() if (os.environ.get("TASKS_SPREADSHEET_KEY") or TASKS_SPREADSHEET_KEY).strip() else wb
            companies, _, resolver = L.build_company_data(main_wb)
            hr_directory = L.build_hr_contact_directory(main_wb, companies, resolver)
        except Exception as exc:
            return page(
                f"""
                <div class="card">
                  <h2>Error</h2>
                  <div class="error-box">{escape(str(exc))}</div>
                  <a class="btn secondary" href="{url_for('admin_tasks_dashboard')}">Back</a>
                </div>
                """
            )

        if request.method == "POST":
            selected_keys = request.form.getlist("sheet_company")
            custom_raw = request.form.get("custom_companies") or ""
            task_scope = L.clean(request.form.get("task_scope")) or TASK_SCOPES[0]
            default_hr_name = L.clean(request.form.get("provided_hr_name"))
            default_hr_phone = L.clean(request.form.get("provided_hr_phone"))
            default_hr_email = L.clean(request.form.get("provided_hr_email"))
            prefill_sheet_contacts = bool(request.form.get("prefill_sheet_contacts"))
            deadline = L.clean(request.form.get("deadline"))
            instructions = L.clean(request.form.get("instructions"))
            send_email = bool(request.form.get("send_email"))

            parsed_custom = _parse_custom_company_lines(
                custom_raw,
                default_hr_name=default_hr_name,
                default_hr_phone=default_hr_phone,
                default_hr_email=default_hr_email,
            )

            if not selected_keys and not parsed_custom:
                return page(
                    f"""
                    <div class="card">
                      <h2>No companies selected</h2>
                      <p>Pick at least one company from the sheet or enter a custom company name.</p>
                      <a class="btn" href="{url_for('admin_assign_tasks_view', person_id=person_id)}">
                        Back
                      </a>
                    </div>
                    """
                )

            ws_t, cols_t, existing_tasks = _load_assignments(wb)
            existing_task_keys = {t.get("Task Key", "").upper() for t in existing_tasks}
            now = _now_ist()
            assigned_items = []

            for k in selected_keys:
                cdata = companies.get(k)
                if not cdata:
                    continue
                comp_name = cdata["display"]
                sheets_str = ", ".join(sorted(cdata["sheets"]))
                init_info = _format_initial_contacts(hr_directory.get(k, []))
                sheet_emails = L.unique_emails(
                    L.emails_in(init_info["hr_email"]) + list(cdata.get("emails") or [])
                )
                sheet_ref_summary = init_info["summary"] or ", ".join(sheet_emails)

                # Keep existing sheet contacts as an explicit unverified reference.
                # Only pre-fill editable HR fields with admin-provided values (or
                # sheet contacts if admin explicitly opted into pre-filling).
                if prefill_sheet_contacts:
                    hr_name = default_hr_name or init_info["hr_name"]
                    hr_phone = default_hr_phone or init_info["hr_phone"]
                    hr_email = ", ".join(
                        L.unique_emails(L.emails_in(default_hr_email) + sheet_emails)
                    )
                else:
                    hr_name = default_hr_name
                    hr_phone = default_hr_phone
                    hr_email = default_hr_email

                admin_shared_bits = [b for b in (default_hr_name, default_hr_phone, default_hr_email) if b]

                tkey = _new_task_key(existing_task_keys)
                existing_task_keys.add(tkey)
                task_row = {
                    "Task ID": _new_id("TSK"),
                    "Task Key": tkey,
                    "Person ID": person["Person ID"],
                    "Person Name": person["Name"],
                    "Person Email": person["Email"],
                    "Company Name": comp_name,
                    "Source Sheet": sheets_str,
                    "Task Scope": task_scope,
                    "Sheet Reference Contacts": sheet_ref_summary,
                    "Initial HR Contacts": " | ".join(admin_shared_bits),
                    "Admin Instructions": instructions,
                    "Deadline": deadline,
                    "Task Status": "Pending",
                    "HR Contact Name": hr_name,
                    "HR Phone": hr_phone,
                    "HR Email": hr_email,
                    "Call Status": "Not Called",
                    "Call Notes & Follow-ups": "",
                    "Mail Sent": "No",
                    "Mail Sent At": "",
                    "Mail Sent To": "",
                    "Mail CC": "",
                    "Mail BCC": "",
                    "Brochure Attached": "",
                    "Help Requested": "No",
                    "Communication / Blockers": "",
                    "Created At": now,
                    "Last Updated": now,
                }
                _write_row_dict(ws_t, cols_t, ws_t.max_row + 1, task_row)
                assigned_items.append({
                    "company": comp_name,
                    "task_key": tkey,
                    "task_url": url_for("task_portal_entry", key=tkey, _external=True),
                    "deadline": deadline,
                })

            for item in parsed_custom:
                tkey = _new_task_key(existing_task_keys)
                existing_task_keys.add(tkey)
                task_row = {
                    "Task ID": _new_id("TSK"),
                    "Task Key": tkey,
                    "Person ID": person["Person ID"],
                    "Person Name": person["Name"],
                    "Person Email": person["Email"],
                    "Company Name": item["company"],
                    "Source Sheet": "Custom",
                    "Task Scope": task_scope,
                    "Sheet Reference Contacts": "",
                    "Initial HR Contacts": item["summary"],
                    "Admin Instructions": instructions,
                    "Deadline": deadline,
                    "Task Status": "Pending",
                    "HR Contact Name": item["hr_name"],
                    "HR Phone": item["hr_phone"],
                    "HR Email": item["hr_email"],
                    "Call Status": "Not Called",
                    "Call Notes & Follow-ups": "",
                    "Mail Sent": "No",
                    "Mail Sent At": "",
                    "Mail Sent To": "",
                    "Mail CC": "",
                    "Mail BCC": "",
                    "Brochure Attached": "",
                    "Help Requested": "No",
                    "Communication / Blockers": "",
                    "Created At": now,
                    "Last Updated": now,
                }
                _write_row_dict(ws_t, cols_t, ws_t.max_row + 1, task_row)
                assigned_items.append({
                    "company": item["company"],
                    "task_key": tkey,
                    "task_url": url_for("task_portal_entry", key=tkey, _external=True),
                    "deadline": deadline,
                })

            _save_tasks_wb(wb)

            msg = f"Assigned {len(assigned_items)} task(s) to {person['Name']}."

            if send_email:
                pw = resolve_pw(request.form)
                if not pw:
                    msg += " Email NOT sent (IITD mailbox password not set)."
                else:
                    portal_url = url_for(
                        "task_portal_entry",
                        key=person["Access Key"],
                        _external=True,
                    )
                    try:
                        _send_key_email(
                            password=pw,
                            person=person,
                            portal_url=portal_url,
                            assigned_tasks=assigned_items,
                            instructions=instructions,
                            task_scope=task_scope,
                        )
                        msg += f" Notification emailed to {person['Email']} ✓"
                    except Exception as mail_exc:
                        msg += f" Tasks saved, but email failed: {mail_exc}"

            return redirect(url_for("admin_tasks_dashboard", msg=msg))

        # GET: render company picker + custom company input + HR details provision
        sorted_companies = sorted(
            companies.items(),
            key=lambda kv: kv[1]["display"].lower(),
        )
        company_items_html = ""
        for k, cdata in sorted_companies:
            sheets_str = ", ".join(sorted(cdata["sheets"]))
            email_count = len(cdata.get("emails") or [])
            company_items_html += f"""
            <label class="comp-item" data-name="{escape(cdata['display'].lower())}"
                   style="display:flex;align-items:flex-start;gap:8px;padding:7px 4px;border-bottom:1px solid var(--line);margin:0;color:var(--fg);font-size:14px;">
              <input type="checkbox" name="sheet_company" value="{escape(k)}" style="margin-top:3px;">
              <span>
                <strong>{escape(cdata['display'])}</strong>
                <span class="muted">[{escape(sheets_str)} · {email_count} sheet email(s)]</span>
              </span>
            </label>
            """

        return page(
            f"""
            <div class="card">
              <h2>Assign Tasks to {escape(person['Name'])}</h2>
              <p class="muted" style="margin-top:0;">
                {escape(person['Email'])} · Personal Key: <code>{escape(person['Access Key'])}</code>
              </p>

              <form method="post">
                <label>Task Scope (Control whether they find contacts or use HR details you share)</label>
                <select name="task_scope">{_scope_options_html()}</select>

                <label>Option A: Enter Custom / New Company Names (one per line)</label>
                <p class="muted" style="margin:2px 0 4px;">
                  Enter just the company name, or include HR details per line as:
                  <code>Company Name | HR Name | HR Phone | HR Email</code>
                </p>
                <textarea name="custom_companies" rows="4"
                  placeholder="Skyroot Aerospace&#10;Agnikul Cosmos | Priya Verma | +91 98XXXXXXXX | hr@agnikul.in"></textarea>

                <div style="background:#f6f8fb;border:1px solid var(--line);border-radius:8px;padding:10px 12px;margin-top:10px;">
                  <strong style="font-size:13px;">Optional: Share HR Details You Already Have</strong>
                  <p class="muted" style="margin:2px 0 6px;">
                    If you already have the HR name, phone, or email for a company you're assigning, enter them here so the assignee can directly call &amp; mail.
                  </p>
                  <label style="margin-top:4px;">HR Name (optional)</label>
                  <input type="text" name="provided_hr_name" placeholder="e.g. Priya Verma">
                  <div class="row">
                    <div>
                      <label>HR Phone (optional)</label>
                      <input type="text" name="provided_hr_phone" placeholder="+91 98XXXXXXXX">
                    </div>
                    <div>
                      <label>HR Email (optional)</label>
                      <input type="text" name="provided_hr_email" placeholder="hr@company.com">
                    </div>
                  </div>
                </div>

                <label>Option B: Pick Existing Companies from Sheets</label>
                <input type="text" id="compFilter" placeholder="Filter companies by name..."
                       oninput="var q=this.value.toLowerCase();document.querySelectorAll('.comp-item').forEach(function(el){{el.style.display=el.dataset.name.indexOf(q)!==-1?'flex':'none';}});">

                <div style="max-height:240px;overflow-y:auto;border:1px solid var(--line);border-radius:8px;padding:4px 8px;margin-top:6px;">
                  {company_items_html or "<p class='muted'>No companies found in sheets.</p>"}
                </div>

                <label style="display:flex;align-items:center;margin-top:8px;color:var(--fg);">
                  <input type="checkbox" name="prefill_sheet_contacts" value="1">
                  Also pre-fill form fields with existing sheet contacts (unchecked = shown only as an unverified reference with a warning)
                </label>

                <label>Deadline (optional)</label>
                <input type="date" name="deadline" style="{DATE_INPUT_STYLE}">

                <label>Instructions / Notes (optional)</label>
                <input type="text" name="instructions"
                       placeholder="e.g. Find HR on SignalHire/Apollo, call first, then send pitch email">

                <label style="display:flex;align-items:center;margin-top:12px;color:var(--fg);">
                  <input type="checkbox" name="send_email" value="1" checked>
                  Send email to {escape(person['Email'])} with keys &amp; assigned companies
                </label>

                {password_field()}

                <button type="submit">Assign Selected Tasks</button>
              </form>

              <a class="btn secondary" href="{url_for('admin_tasks_dashboard')}">
                Back to Task Manager
              </a>
            </div>
            """
        )

    # -----------------------------------------------------------------
    # ADMIN: SEND REMINDER (SINGLE PERSON & BULK)
    # -----------------------------------------------------------------

    @app.route("/admin/tasks/person/<person_id>/remind", methods=["POST"])
    @mail_login_required
    def admin_remind_person(person_id):
        custom_note = L.clean(request.form.get("custom_note"))
        reminder_deadline = L.clean(request.form.get("reminder_deadline"))
        overwrite_deadline = bool(request.form.get("overwrite_deadline"))
        try:
            wb = _get_tasks_wb()
            ws_p, cols_p, people = _load_assignees(wb)
            ws_t, cols_t, tasks = _load_assignments(wb)
            person = _find_person_by_id(people, person_id)
            if not person or person.get("Status", "").lower() != "active":
                return redirect(
                    url_for("admin_tasks_dashboard", msg="Person not found or deleted.")
                )

            pending = [
                t
                for t in _active_tasks(tasks)
                if t.get("Person ID") == person_id
                and t.get("Task Status", "").lower() != "completed"
            ]
            if not pending:
                return redirect(
                    url_for(
                        "admin_tasks_dashboard",
                        msg=f"{person['Name']} has no pending tasks to remind about.",
                    )
                )

            pw = resolve_pw(request.form)
            if not pw:
                return redirect(
                    url_for(
                        "admin_tasks_dashboard",
                        msg="IITD mailbox password is required to send reminder emails.",
                    )
                )

            dl_updated = _apply_reminder_deadline(
                ws_t,
                cols_t,
                pending,
                reminder_deadline,
                overwrite=overwrite_deadline,
            )
            portal_url = url_for(
                "task_portal_entry",
                key=person["Access Key"],
                _external=True,
            )
            _send_reminder_email(
                password=pw,
                person=person,
                portal_url=portal_url,
                pending_tasks=pending,
                custom_note=custom_note,
            )
            _write_row_dict(ws_p, cols_p, person["_row"], {"Last Reminded At": _now_ist()})
            _save_tasks_wb(wb)

            dl_msg = f", set deadline {reminder_deadline} on {dl_updated} task(s)" if dl_updated else ""
            return redirect(
                url_for(
                    "admin_tasks_dashboard",
                    msg=f"Reminder sent to {person['Name']} ({len(pending)} pending task(s){dl_msg}) ✓",
                )
            )
        except Exception as exc:
            return redirect(
                url_for("admin_tasks_dashboard", msg=f"Failed to send reminder: {exc}")
            )

    @app.route("/admin/tasks/remind-all", methods=["POST"])
    @mail_login_required
    def admin_remind_all():
        custom_note = L.clean(request.form.get("custom_note"))
        reminder_deadline = L.clean(request.form.get("reminder_deadline"))
        overwrite_deadline = bool(request.form.get("overwrite_deadline"))
        try:
            wb = _get_tasks_wb()
            ws_p, cols_p, people = _load_assignees(wb)
            ws_t, cols_t, tasks = _load_assignments(wb)
            pw = resolve_pw(request.form)
            if not pw:
                return redirect(
                    url_for(
                        "admin_tasks_dashboard",
                        msg="IITD mailbox password is required to send bulk reminders.",
                    )
                )

            active_people = _active_assignees(people)
            active_tasks = _active_tasks(tasks)
            sent_count = 0
            skipped_count = 0
            total_dl_updated = 0
            failed_names = []
            now = _now_ist()

            for p in active_people:
                pending = [
                    t
                    for t in active_tasks
                    if t.get("Person ID") == p["Person ID"]
                    and t.get("Task Status", "").lower() != "completed"
                ]
                if not pending:
                    skipped_count += 1
                    continue
                total_dl_updated += _apply_reminder_deadline(
                    ws_t,
                    cols_t,
                    pending,
                    reminder_deadline,
                    overwrite=overwrite_deadline,
                )
                portal_url = url_for(
                    "task_portal_entry",
                    key=p["Access Key"],
                    _external=True,
                )
                try:
                    _send_reminder_email(
                        password=pw,
                        person=p,
                        portal_url=portal_url,
                        pending_tasks=pending,
                        custom_note=custom_note,
                    )
                    _write_row_dict(ws_p, cols_p, p["_row"], {"Last Reminded At": now})
                    sent_count += 1
                except Exception:
                    failed_names.append(p["Name"])

            _save_tasks_wb(wb)
            msg = f"Sent reminders to {sent_count} person(s)."
            if total_dl_updated:
                msg += f" Set deadline {reminder_deadline} on {total_dl_updated} task(s)."
            if skipped_count:
                msg += f" Skipped {skipped_count} with no pending tasks."
            if failed_names:
                msg += f" Failed for: {', '.join(failed_names)}."
            return redirect(url_for("admin_tasks_dashboard", msg=msg))
        except Exception as exc:
            return redirect(
                url_for("admin_tasks_dashboard", msg=f"Bulk reminder error: {exc}")
            )

    # -----------------------------------------------------------------
    # ADMIN: REPLY TO ASSIGNEE DIFFICULTY / MESSAGE
    # -----------------------------------------------------------------

    @app.route("/admin/tasks/task/<task_id>/reply", methods=["POST"])
    @mail_login_required
    def admin_reply_task(task_id):
        reply_text = (request.form.get("reply_text") or "").strip()
        resolve_help = bool(request.form.get("resolve_help"))
        email_reply = bool(request.form.get("email_reply"))

        if not reply_text:
            return redirect(
                url_for("admin_tasks_dashboard", msg="Reply text cannot be empty.")
            )

        try:
            wb = _get_tasks_wb()
            _, _, people = _load_assignees(wb)
            ws_t, cols_t, tasks = _load_assignments(wb)

            target_task = None
            for t in tasks:
                if t.get("Task ID") == task_id:
                    target_task = t
                    break

            if not target_task:
                return redirect(
                    url_for("admin_tasks_dashboard", msg="Task not found.")
                )

            now = _now_ist()
            existing_thread = target_task.get("Communication / Blockers") or ""
            entry = f"[{now}] Admin: {reply_text}"
            new_thread = f"{existing_thread}\n{entry}" if existing_thread else entry

            updates = {
                "Communication / Blockers": new_thread,
                "Last Updated": now,
            }
            if resolve_help:
                updates["Help Requested"] = "No"

            _write_row_dict(ws_t, cols_t, target_task["_row"], updates)
            _save_tasks_wb(wb)

            msg = f"Reply posted on {target_task['Company Name']} ✓"

            if email_reply:
                person = _find_person_by_id(people, target_task.get("Person ID"))
                pw = resolve_pw(request.form)
                if person and pw:
                    open_key = target_task.get("Task Key") or person["Access Key"]
                    task_url = url_for(
                        "task_portal_entry",
                        key=open_key,
                        _external=True,
                    )
                    try:
                        _send_admin_reply_email(
                            password=pw,
                            person=person,
                            task=target_task,
                            reply_text=reply_text,
                            task_url=task_url,
                        )
                        msg += f" & emailed to {person['Email']}."
                    except Exception as mail_exc:
                        msg += f" (Email failed: {mail_exc})"

            return redirect(url_for("admin_tasks_dashboard", msg=msg))
        except Exception as exc:
            return redirect(
                url_for("admin_tasks_dashboard", msg=f"Error posting reply: {exc}")
            )

    # -----------------------------------------------------------------
    # ADMIN: RESEND KEY EMAIL
    # -----------------------------------------------------------------

    @app.route("/admin/tasks/person/<person_id>/resend-key", methods=["POST"])
    @mail_login_required
    def admin_resend_key(person_id):
        try:
            wb = _get_tasks_wb()
            _, _, people = _load_assignees(wb)
            _, _, tasks = _load_assignments(wb)
            person = _find_person_by_id(people, person_id)
            if not person or person.get("Status", "").lower() != "active":
                return redirect(
                    url_for("admin_tasks_dashboard", msg="Person not found or deleted.")
                )

            pw = resolve_pw(request.form)
            if not pw:
                return redirect(
                    url_for(
                        "admin_tasks_dashboard",
                        msg="IITD mailbox password is required to send the key email.",
                    )
                )

            open_items = []
            for t in _active_tasks(tasks):
                if (
                    t.get("Person ID") == person_id
                    and t.get("Task Status", "").lower() != "completed"
                ):
                    tkey = t.get("Task Key") or ""
                    open_items.append({
                        "company": t["Company Name"],
                        "task_key": tkey,
                        "task_url": (
                            url_for("task_portal_entry", key=tkey, _external=True)
                            if tkey
                            else ""
                        ),
                        "deadline": t.get("Deadline") or "",
                    })

            portal_url = url_for(
                "task_portal_entry",
                key=person["Access Key"],
                _external=True,
            )
            _send_key_email(
                password=pw,
                person=person,
                portal_url=portal_url,
                assigned_tasks=open_items,
            )
            return redirect(
                url_for(
                    "admin_tasks_dashboard",
                    msg=f"Key & task email sent to {person['Email']} ✓",
                )
            )
        except Exception as exc:
            return redirect(
                url_for("admin_tasks_dashboard", msg=f"Failed to send email: {exc}")
            )

    # -----------------------------------------------------------------
    # ADMIN: DELETE PERSON
    # -----------------------------------------------------------------

    @app.route("/admin/tasks/person/<person_id>/delete", methods=["POST"])
    @mail_login_required
    def admin_delete_person(person_id):
        try:
            wb = _get_tasks_wb()
            ws_p, cols_p, people = _load_assignees(wb)
            person = _find_person_by_id(people, person_id)
            if not person:
                return redirect(
                    url_for("admin_tasks_dashboard", msg="Person not found.")
                )
            _write_row_dict(ws_p, cols_p, person["_row"], {"Status": "Deleted"})
            _save_tasks_wb(wb)
            return redirect(
                url_for(
                    "admin_tasks_dashboard",
                    msg=f"Deleted {person['Name']}. Their access keys are now revoked.",
                )
            )
        except Exception as exc:
            return redirect(
                url_for("admin_tasks_dashboard", msg=f"Error deleting person: {exc}")
            )

    # -----------------------------------------------------------------
    # ADMIN: EDIT / ADD DETAILS TO AN EXISTING TASK (NO EMAIL)
    # -----------------------------------------------------------------

    @app.route("/admin/tasks/task/<task_id>/edit", methods=["POST"])
    @mail_login_required
    def admin_edit_task(task_id):
        try:
            wb = _get_tasks_wb()
            ws_t, cols_t, tasks = _load_assignments(wb)

            target_task = None
            for t in tasks:
                if t.get("Task ID") == task_id:
                    target_task = t
                    break

            if not target_task:
                return redirect(
                    url_for("admin_tasks_dashboard", msg="Task not found.")
                )

            now = _now_ist()
            task_scope = L.clean(request.form.get("task_scope")) or target_task.get("Task Scope") or TASK_SCOPES[0]
            task_status = L.clean(request.form.get("task_status")) or target_task.get("Task Status") or "Pending"
            deadline = L.clean(request.form.get("deadline"))
            admin_instructions = L.clean(request.form.get("admin_instructions"))
            initial_hr_contacts = L.clean(request.form.get("initial_hr_contacts"))
            hr_name = L.clean(request.form.get("hr_name"))
            hr_phone = L.clean(request.form.get("hr_phone"))
            hr_email = L.clean(request.form.get("hr_email"))
            admin_note = (request.form.get("admin_note") or "").strip()

            # If admin entered HR fields but left summary blank, auto-build a clean summary
            if not initial_hr_contacts and (hr_name or hr_phone or hr_email):
                bits = [b for b in (hr_name, hr_phone, hr_email) if b]
                initial_hr_contacts = " | ".join(bits)

            existing_notes = target_task.get("Call Notes & Follow-ups") or ""
            if admin_note:
                entry = f"[{now}] [Admin] {admin_note}"
                combined_notes = f"{existing_notes}\n{entry}" if existing_notes else entry
            else:
                combined_notes = existing_notes

            _write_row_dict(
                ws_t,
                cols_t,
                target_task["_row"],
                {
                    "Task Scope": task_scope,
                    "Task Status": task_status,
                    "Admin Instructions": admin_instructions,
                    "Deadline": deadline,
                    "Initial HR Contacts": initial_hr_contacts,
                    "HR Contact Name": hr_name,
                    "HR Phone": hr_phone,
                    "HR Email": hr_email,
                    "Call Notes & Follow-ups": combined_notes,
                    "Last Updated": now,
                },
            )
            _save_tasks_wb(wb)
            return redirect(
                url_for(
                    "admin_tasks_dashboard",
                    msg=f"Updated details for {target_task['Company Name']} (no email sent) ✓",
                )
            )
        except Exception as exc:
            return redirect(
                url_for("admin_tasks_dashboard", msg=f"Error updating task: {exc}")
            )

    # -----------------------------------------------------------------
    # ADMIN: DELETE SINGLE TASK
    # -----------------------------------------------------------------

    @app.route("/admin/tasks/task/<task_id>/delete", methods=["POST"])
    @mail_login_required
    def admin_delete_task(task_id):
        try:
            wb = _get_tasks_wb()
            ws_t, cols_t, tasks = _load_assignments(wb)
            for t in tasks:
                if t.get("Task ID") == task_id:
                    _write_row_dict(
                        ws_t,
                        cols_t,
                        t["_row"],
                        {"Task Status": "Deleted", "Last Updated": _now_ist()},
                    )
                    _save_tasks_wb(wb)
                    return redirect(
                        url_for(
                            "admin_tasks_dashboard",
                            msg=f"Deleted task for {t['Company Name']}. Its Task Key is now revoked.",
                        )
                    )
            return redirect(
                url_for("admin_tasks_dashboard", msg="Task not found.")
            )
        except Exception as exc:
            return redirect(
                url_for("admin_tasks_dashboard", msg=f"Error deleting task: {exc}")
            )

    # =================================================================
    # ASSIGNEE PORTAL: ENTRY WITH PERSONAL KEY OR TASK KEY (PUBLIC)
    # =================================================================

    @app.route("/tasks", methods=["GET", "POST"])
    def task_portal_entry():
        error = None

        raw_key = ""
        if request.method == "POST":
            raw_key = L.clean(request.form.get("access_key"))
        elif request.args.get("key"):
            raw_key = L.clean(request.args.get("key"))

        if raw_key:
            try:
                wb = _get_tasks_wb()
                _, _, people = _load_assignees(wb)
                _, _, all_tasks = _load_assignments(wb)

                # 1. Try Personal Key (OCS-XXXX-XXXX)
                person = _find_person_by_key(people, raw_key)
                if person:
                    session["task_access_key"] = person["Access Key"]
                    session["task_person_id"] = person["Person ID"]
                    session["task_key_mode"] = "person"
                    session.pop("task_only_id", None)
                    return redirect(url_for("task_portal_home"))

                # 2. Try Task-Specific Key (TSK-XXXX-XXXX)
                task, task_person = _find_task_by_key(all_tasks, people, raw_key)
                if task and task_person:
                    session["task_access_key"] = task["Task Key"]
                    session["task_person_id"] = task_person["Person ID"]
                    session["task_key_mode"] = "task"
                    session["task_only_id"] = task["Task ID"]
                    return redirect(url_for("task_item_view", task_id=task["Task ID"]))

                error = "Invalid or revoked key. Please check the Personal Key or Task Key sent to your email."
            except Exception as exc:
                error = f"Could not verify key: {exc}"
        elif session.get("task_access_key") and not request.args.get("switch"):
            if session.get("task_key_mode") == "task" and session.get("task_only_id"):
                return redirect(url_for("task_item_view", task_id=session["task_only_id"]))
            return redirect(url_for("task_portal_home"))

        return page(
            """
            <div class="card">
              <h2>Assigned Tasks Portal</h2>
              <p class="muted">
                Enter your <strong>Personal Key</strong> (<code>OCS-...</code>) to see all your tasks, or a <strong>Task Key</strong> (<code>TSK-...</code>) to open one specific company task.
              </p>
              <form method="post">
                <label>Personal Key or Task Key</label>
                <input type="text" name="access_key" placeholder="e.g. OCS-ABCD-1234 or TSK-WXYZ-5678"
                       style="text-transform:uppercase;" autofocus required>
                <button type="submit">Open Tasks</button>
              </form>
              <a class="btn secondary" href="/">Back to home</a>
            </div>
            """,
            flash=error,
        )

    @app.route("/tasks/logout", methods=["POST"])
    def task_portal_logout():
        _clear_task_session()
        return redirect(url_for("task_portal_entry"))

    # =================================================================
    # ASSIGNEE PORTAL: MY TASKS LIST
    # =================================================================

    @app.route("/tasks/portal", methods=["GET"])
    def task_portal_home():
        flash_msg = request.args.get("msg") or None
        try:
            wb = _get_tasks_wb()
            person, mode, only_task_id = _get_session_context(wb)
            if not person:
                return redirect(url_for("task_portal_entry"))
            if mode == "task" and only_task_id:
                return redirect(url_for("task_item_view", task_id=only_task_id))
            _, _, all_tasks = _load_assignments(wb)
        except Exception as exc:
            return page(
                f"""
                <div class="card">
                  <h2>Error loading tasks</h2>
                  <div class="error-box">{escape(str(exc))}</div>
                  <a class="btn secondary" href="{url_for('task_portal_entry')}">Back</a>
                </div>
                """
            )

        my_tasks = [
            t
            for t in _active_tasks(all_tasks)
            if t.get("Person ID") == person["Person ID"]
        ]

        cards_html = ""
        if not my_tasks:
            cards_html = "<p class='muted'>No tasks assigned to you right now.</p>"
        else:
            for t in my_tasks:
                mail_badge = (
                    "<span class='tag sent'>Mailed ✓</span>"
                    if t.get("Mail Sent", "").upper().startswith("SENT")
                    else "<span class='tag'>Not Mailed</span>"
                )
                help_badge = (
                    "<span class='tag fail'>Help Requested</span>"
                    if t.get("Help Requested", "").lower() == "yes"
                    else ""
                )
                scope = t.get("Task Scope") or TASK_SCOPES[0]
                tkey = t.get("Task Key") or ""
                cards_html += f"""
                <div style="border:1px solid var(--line);border-radius:8px;padding:12px;margin-bottom:10px;">
                  <strong>{escape(t['Company Name'])}</strong>
                  <div class="muted" style="margin-top:2px;">
                    {escape(scope)}
                    {f" · Key: <code>{escape(tkey)}</code>" if tkey else ""}
                  </div>
                  <div style="margin-top:4px;">
                    {_status_badge(t.get('Task Status'))}
                    {_deadline_badge(t.get('Deadline'), t.get('Task Status'))}
                    <span class="tag">{escape(t.get('Call Status') or 'Not Called')}</span>
                    {mail_badge}
                    {help_badge}
                  </div>
                  <div class="muted" style="margin-top:6px;">
                    HR: {escape(t.get('HR Contact Name') or 'Not added yet')}
                    {(' · ' + escape(t['HR Phone'])) if t.get('HR Phone') else ''}
                    {(' · ' + escape(t['HR Email'])) if t.get('HR Email') else ''}
                  </div>
                  {f"<div class='muted' style='margin-top:4px;'>Note: {escape(t['Admin Instructions'])}</div>" if t.get('Admin Instructions') else ""}
                  <a class="btn" style="text-align:center;font-size:14px;padding:10px;"
                     href="{url_for('task_item_view', task_id=t['Task ID'])}">
                    Open / Update Task
                  </a>
                </div>
                """

        return page(
            f"""
            <div class="card">
              <h2>My Assigned Tasks</h2>
              <p class="muted" style="margin-top:0;">
                Signed in as <strong>{escape(person['Name'])}</strong> ({escape(person['Email'])})
              </p>
              <form method="post" action="{url_for('task_portal_logout')}">
                <button type="submit" class="secondary" style="font-size:14px;padding:9px;">
                  Lock / Switch Key
                </button>
              </form>
            </div>

            <div class="card">
              <h2>Companies ({len(my_tasks)})</h2>
              {cards_html}
            </div>
            """,
            flash=flash_msg,
        )

    # =================================================================
    # ASSIGNEE PORTAL: SINGLE COMPANY TASK WORKSPACE
    # =================================================================

    @app.route("/tasks/item/<task_id>", methods=["GET", "POST"])
    def task_item_view(task_id):
        flash_msg = request.args.get("msg") or None

        try:
            wb = _get_tasks_wb()
            person, mode, only_task_id = _get_session_context(wb)
            if not person:
                return redirect(url_for("task_portal_entry"))

            # If unlocked with a Task Key, strictly restrict to that task only
            if mode == "task" and only_task_id != task_id:
                return redirect(url_for("task_item_view", task_id=only_task_id))

            ws_t, cols_t, all_tasks = _load_assignments(wb)
            task = None
            for t in _active_tasks(all_tasks):
                if t.get("Task ID") == task_id and t.get("Person ID") == person["Person ID"]:
                    task = t
                    break
        except Exception as exc:
            return page(
                f"""
                <div class="card">
                  <h2>Error</h2>
                  <div class="error-box">{escape(str(exc))}</div>
                  <a class="btn secondary" href="{url_for('task_portal_entry')}">Back</a>
                </div>
                """
            )

        if not task:
            if mode == "task":
                _clear_task_session()
                return redirect(url_for("task_portal_entry"))
            return redirect(
                url_for("task_portal_home", msg="Task not found or has been deleted.")
            )

        if request.method == "POST":
            action = (request.form.get("action") or "").strip()

            # ----- PART 1: SAVE CONTACT / CALL / FOLLOW-UP DETAILS -----
            if action == "save_details":
                hr_name = L.clean(request.form.get("hr_name"))
                hr_phone = L.clean(request.form.get("hr_phone"))
                hr_email = L.clean(request.form.get("hr_email"))
                call_status = L.clean(request.form.get("call_status")) or "Not Called"
                task_status = L.clean(request.form.get("task_status")) or "In Progress"
                base_notes = (request.form.get("call_notes") or "").strip()
                new_followup = (request.form.get("new_followup") or "").strip()

                now = _now_ist()
                combined_notes = base_notes
                if new_followup:
                    entry = f"[{now}] {new_followup}"
                    combined_notes = (
                        f"{combined_notes}\n{entry}" if combined_notes else entry
                    )

                _write_row_dict(
                    ws_t,
                    cols_t,
                    task["_row"],
                    {
                        "HR Contact Name": hr_name,
                        "HR Phone": hr_phone,
                        "HR Email": hr_email,
                        "Call Status": call_status,
                        "Task Status": task_status,
                        "Call Notes & Follow-ups": combined_notes,
                        "Last Updated": now,
                    },
                )
                _save_tasks_wb(wb)
                return redirect(
                    url_for(
                        "task_item_view",
                        task_id=task_id,
                        msg="Task details & follow-up saved ✓",
                    )
                )

            # ----- PART 2: SEND PITCH EMAIL TO HR (WITH ASSIGNEE IN CC/BCC) -----
            if action == "send_pitch":
                to_raw = request.form.get("to_emails") or ""
                recipients = L.unique_emails(L.emails_in(to_raw))

                copy_raw = request.form.get("assignee_copy_email") or person["Email"]
                copy_emails = L.unique_emails(L.emails_in(copy_raw))
                copy_mode = (request.form.get("copy_mode") or "cc").strip().lower()
                if copy_mode not in {"cc", "bcc"}:
                    copy_mode = "cc"

                if not recipients:
                    return redirect(
                        url_for(
                            "task_item_view",
                            task_id=task_id,
                            msg="Please enter at least one valid HR email address in the To field.",
                        )
                    )

                if not copy_emails:
                    return redirect(
                        url_for(
                            "task_item_view",
                            task_id=task_id,
                            msg="Please enter your own valid email address to be included in CC or BCC.",
                        )
                    )

                pw = resolve_pw(request.form)
                if not pw:
                    return redirect(
                        url_for(
                            "task_item_view",
                            task_id=task_id,
                            msg="IITD mailbox password is not configured on the server. Please ask the admin.",
                        )
                    )

                cc_list = list(L.CC)
                bcc_list = list(L.BCC)
                if copy_mode == "cc":
                    cc_list = L.unique_emails(cc_list + copy_emails)
                else:
                    bcc_list = L.unique_emails(bcc_list + copy_emails)

                attach_brochure = bool(request.form.get("brochure"))
                resolved_brochure = (
                    _resolve_brochure_path(brochure_path) if attach_brochure else None
                )

                try:
                    L.send_one_via_roundcube(
                        password=pw,
                        recipients=recipients,
                        company=task["Company Name"],
                        subject=L.SUBJECT,
                        body=L.body_for(task["Company Name"]),
                        brochure_path=resolved_brochure,
                        cc_list=cc_list,
                        bcc_list=bcc_list,
                    )
                except Exception as exc:
                    return redirect(
                        url_for(
                            "task_item_view",
                            task_id=task_id,
                            msg=f"Failed to send pitch email: {exc}",
                        )
                    )

                now = _now_ist()
                merged_hr_emails = L.unique_emails(
                    L.emails_in(task.get("HR Email")) + recipients
                )
                merged_sent_to = L.unique_emails(
                    L.emails_in(task.get("Mail Sent To")) + recipients
                )
                next_task_status = task.get("Task Status") or "In Progress"
                if next_task_status.lower() == "pending":
                    next_task_status = "In Progress"

                _write_row_dict(
                    ws_t,
                    cols_t,
                    task["_row"],
                    {
                        "HR Email": ", ".join(merged_hr_emails),
                        "Mail Sent": "SENT",
                        "Mail Sent At": now,
                        "Mail Sent To": ", ".join(merged_sent_to),
                        "Mail CC": ", ".join(cc_list),
                        "Mail BCC": ", ".join(bcc_list),
                        "Brochure Attached": "Yes" if resolved_brochure else "No",
                        "Task Status": next_task_status,
                        "Last Updated": now,
                    },
                )
                _save_tasks_wb(wb)

                return redirect(
                    url_for(
                        "task_item_view",
                        task_id=task_id,
                        msg=(
                            f"Pitch email sent to {', '.join(recipients)} "
                            f"(with {', '.join(copy_emails)} in {copy_mode.upper()}) ✓"
                        ),
                    )
                )

            # ----- PART 3: REPORT DIFFICULTY / MESSAGE ADMIN -----
            if action == "send_message":
                message_text = (request.form.get("help_message") or "").strip()
                flag_help = bool(request.form.get("flag_help"))

                if not message_text:
                    return redirect(
                        url_for(
                            "task_item_view",
                            task_id=task_id,
                            msg="Please enter a message before sending.",
                        )
                    )

                now = _now_ist()
                existing_thread = task.get("Communication / Blockers") or ""
                entry = f"[{now}] {person['Name']}: {message_text}"
                new_thread = f"{existing_thread}\n{entry}" if existing_thread else entry

                updates = {
                    "Communication / Blockers": new_thread,
                    "Last Updated": now,
                }
                if flag_help:
                    updates["Help Requested"] = "Yes"

                _write_row_dict(ws_t, cols_t, task["_row"], updates)
                _save_tasks_wb(wb)

                pw = resolve_pw(request.form)
                if pw:
                    try:
                        admin_url = url_for(
                            "admin_tasks_dashboard",
                            status="__help__",
                            _external=True,
                        )
                        _send_help_alert_to_admin(
                            password=pw,
                            person=person,
                            task=task,
                            message_text=message_text,
                            admin_url=admin_url,
                        )
                    except Exception:
                        pass

                return redirect(
                    url_for(
                        "task_item_view",
                        task_id=task_id,
                        msg="Your message has been sent to the admin ✓",
                    )
                )

        # GET: render the 3-part task workspace
        call_options = "".join(
            f"<option value='{escape(opt)}' {'selected' if opt == (task.get('Call Status') or 'Not Called') else ''}>"
            f"{escape(opt)}</option>"
            for opt in CALL_STATUSES
        )
        status_options = "".join(
            f"<option value='{escape(opt)}' {'selected' if opt == (task.get('Task Status') or 'Pending') else ''}>"
            f"{escape(opt)}</option>"
            for opt in TASK_STATUSES
        )

        already_mailed_banner = ""
        if task.get("Mail Sent", "").upper().startswith("SENT"):
            already_mailed_banner = f"""
            <div class="success-box">
              <strong>Pitch email already sent</strong> on {escape(task.get('Mail Sent At') or '')}
              to <code>{escape(task.get('Mail Sent To') or '')}</code>.
              You can still send again below if you found a new HR email.
            </div>
            """

        resolved_brochure = _resolve_brochure_path(brochure_path)
        brochure_label = (
            f"Attach brochure ({escape(os.path.basename(resolved_brochure))})"
            if resolved_brochure
            else "Attach brochure (file not found on server)"
        )

        pw_input_html = password_field("IITD mailbox password (if not pre-configured)")
        scope = task.get("Task Scope") or TASK_SCOPES[0]
        is_hr_provided = "provided" in scope.lower()
        scope_guidance = (
            "The admin has shared the HR details below — go straight to calling/reaching out and mailing."
            if is_hr_provided
            else "Find the HR contact (e.g., via SignalHire, Apollo.io, or LinkedIn), call/reach out, and save the verified details below."
        )
        thread_html = _render_thread_html(task.get("Communication / Blockers") or "")

        # Show admin-shared HR details vs. unverified existing sheet reference contacts separately
        admin_contacts_box = ""
        if task.get("Initial HR Contacts"):
            admin_contacts_box = f"""
            <div class="success-box" style="margin:8px 0;">
              <strong>HR Details Shared by Admin:</strong><br>
              {escape(task['Initial HR Contacts'])}
            </div>
            """

        sheet_ref_box = ""
        if task.get("Sheet Reference Contacts"):
            sheet_ref_box = f"""
            <div class="flash" style="margin:8px 0;">
              <strong>Existing Contacts Found in Master Sheet (Reference Only — May Be Outdated or Wrong):</strong><br>
              {escape(task['Sheet Reference Contacts'])}
              <div class="muted" style="margin-top:4px;">
                Please verify these before calling or emailing, and enter the verified contact details in Part 1 below.
              </div>
            </div>
            """

        nav_btn = (
            f"""<a class="btn secondary" href="{url_for('task_portal_home')}">← Back to My Tasks</a>"""
            if mode == "person"
            else f"""
            <form method="post" action="{url_for('task_portal_logout')}" style="margin:0;">
              <button type="submit" class="secondary">Lock / Switch Key</button>
            </form>
            """
        )

        return page(
            f"""
            <div class="card">
              <h2>{escape(task['Company Name'])}</h2>
              <div style="margin-bottom:8px;">
                {_status_badge(task.get('Task Status'))}
                {_deadline_badge(task.get('Deadline'), task.get('Task Status'))}
                <span class="tag">{escape(task.get('Call Status') or 'Not Called')}</span>
                <span class="tag">{escape(task.get('Source Sheet') or 'Custom')}</span>
                {'<span class="tag fail">Help Requested</span>' if task.get('Help Requested', '').lower() == 'yes' else ''}
              </div>
              <p style="margin:6px 0;font-size:14px;"><strong>Task Scope:</strong> {escape(scope)}</p>
              {f"<p class='muted' style='margin:4px 0;'>Task Key: <code>{escape(task['Task Key'])}</code></p>" if task.get('Task Key') else ""}
              {f"<p style='margin:6px 0;font-size:14px;'><strong>Instructions:</strong> {escape(task['Admin Instructions'])}</p>" if task.get('Admin Instructions') else ""}
              {admin_contacts_box}
              {sheet_ref_box}
              {nav_btn}
            </div>

            <div class="card">
              <h2>Part 1 — HR Contact, Calling &amp; Follow-up</h2>
              <p class="muted" style="margin-top:0;">
                {escape(scope_guidance)} You can re-open this task anytime to add follow-up updates.
              </p>
              <form method="post">
                <input type="hidden" name="action" value="save_details">

                <div class="row">
                  <div>
                    <label>Task Status</label>
                    <select name="task_status">{status_options}</select>
                  </div>
                  <div>
                    <label>Call Status</label>
                    <select name="call_status">{call_options}</select>
                  </div>
                </div>

                <label>Verified HR Contact Name</label>
                <input type="text" name="hr_name" value="{escape(task.get('HR Contact Name') or '')}"
                       placeholder="e.g. Priya Verma">

                <label>Verified HR Phone Number(s)</label>
                <input type="text" name="hr_phone" value="{escape(task.get('HR Phone') or '')}"
                       placeholder="e.g. +91 98XXXXXXXX">

                <label>Verified HR Email Address(es)</label>
                <input type="text" name="hr_email" value="{escape(task.get('HR Email') or '')}"
                       placeholder="e.g. hr@company.com, careers@company.com">

                <label>Add New Follow-up Update (auto-timestamped)</label>
                <textarea name="new_followup" rows="2"
                  placeholder="e.g. Called HR, asked to share brochure and follow up on Monday..."></textarea>

                <label>Saved Notes &amp; Follow-up History</label>
                <textarea name="call_notes" rows="4"
                  placeholder="Previous call notes and follow-ups appear here...">{escape(task.get('Call Notes & Follow-ups') or '')}</textarea>

                <button type="submit">Save / Submit Details</button>
              </form>
            </div>

            <div class="card">
              <h2>Part 2 — Send Pitch Email to HR</h2>
              <p class="muted" style="margin-top:0;">
                Send the official OCS IIT Delhi hiring invitation after speaking with HR — or directly if you couldn't find a phone number.
              </p>
              {already_mailed_banner}
              <form method="post">
                <input type="hidden" name="action" value="send_pitch">

                <label>To (HR Email Address(es), comma-separated)</label>
                <input type="text" name="to_emails"
                       value="{escape(task.get('HR Email') or '')}"
                       placeholder="hr@company.com" required>

                <div class="row">
                  <div>
                    <label>Your Email (included in CC or BCC)</label>
                    <input type="text" name="assignee_copy_email"
                           value="{escape(person['Email'])}" required>
                  </div>
                  <div>
                    <label>Include Your Email In</label>
                    <select name="copy_mode">
                      <option value="cc" selected>CC</option>
                      <option value="bcc">BCC</option>
                    </select>
                  </div>
                </div>

                <p class="muted" style="margin:8px 0 4px;">
                  <strong>Standard CC:</strong> {escape(', '.join(L.CC))}<br>
                  <strong>Standard BCC:</strong> {escape(', '.join(L.BCC))}
                </p>

                <label style="display:flex;align-items:center;margin-top:10px;color:var(--fg);">
                  <input type="checkbox" name="brochure" value="1" {'checked' if resolved_brochure else ''}>
                  {brochure_label}
                </label>

                {pw_input_html}

                <button type="submit"
                        onclick="return confirm('Send the official OCS pitch email to the HR address(es) entered above?');">
                  Send Pitch Email to HR
                </button>
              </form>
            </div>

            <div class="card">
              <h2>Part 3 — Facing a Difficulty? Message Admin</h2>
              <p class="muted" style="margin-top:0;">
                Unable to find a valid contact, stuck on a response, or need help finishing this task? Send a message here — the admin will see it and can reply right in this thread.
              </p>
              <div style="margin-bottom:10px;">
                {thread_html}
              </div>
              <form method="post">
                <input type="hidden" name="action" value="send_message">
                <label>Your Message / Difficulty</label>
                <textarea name="help_message" rows="2"
                  placeholder="e.g. Could not find valid HR phone on SignalHire/Apollo, or HR asked for placement policy..." required></textarea>
                <label style="display:flex;align-items:center;margin-top:8px;color:var(--fg);">
                  <input type="checkbox" name="flag_help" value="1" checked>
                  Flag this task as needing admin help / blocked
                </label>
                <button type="submit" class="secondary">Send Message to Admin</button>
              </form>
            </div>
            """,
            flash=flash_msg,
        )
