"""Lead storage: SQLite as the source of truth, optional Google Sheets mirror, Excel export."""
from __future__ import annotations

import logging
import sqlite3
from dataclasses import astuple, dataclass, fields
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

log = logging.getLogger(__name__)

STATUSES = {
    "new": "🆕 New",
    "in_progress": "🟡 In progress",
    "done": "✅ Done",
    "spam": "🚫 Spam",
}


@dataclass
class Lead:
    id: int
    created_at: str
    user_id: int
    username: str
    name: str
    service: str
    budget: str
    contact: str
    details: str
    status: str


HEADERS = ["ID", "Created", "Telegram ID", "Username", "Name", "Service", "Budget", "Contact", "Details", "Status"]
WIDTHS = [6, 17, 13, 16, 18, 24, 14, 24, 50, 14]


class LeadStore:
    def __init__(self, path: Path):
        path.parent.mkdir(parents=True, exist_ok=True)
        self.db = sqlite3.connect(path, check_same_thread=False)
        self.db.row_factory = sqlite3.Row
        self.db.execute(
            """CREATE TABLE IF NOT EXISTS leads (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                created_at TEXT NOT NULL,
                user_id INTEGER NOT NULL,
                username TEXT,
                name TEXT,
                service TEXT,
                budget TEXT,
                contact TEXT,
                details TEXT,
                status TEXT NOT NULL DEFAULT 'new'
            )"""
        )
        self.db.commit()

    def _row(self, row: sqlite3.Row | None) -> Lead | None:
        return Lead(**dict(row)) if row else None

    def add(self, user_id: int, username: str, name: str, service: str, budget: str,
            contact: str, details: str) -> Lead:
        created = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cur = self.db.execute(
            "INSERT INTO leads (created_at, user_id, username, name, service, budget, contact, details) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            (created, user_id, username, name, service, budget, contact, details),
        )
        self.db.commit()
        return self.get(cur.lastrowid)

    def get(self, lead_id: int) -> Lead | None:
        return self._row(self.db.execute("SELECT * FROM leads WHERE id = ?", (lead_id,)).fetchone())

    def set_status(self, lead_id: int, status: str) -> Lead | None:
        if status not in STATUSES:
            raise ValueError(f"unknown status {status!r}")
        self.db.execute("UPDATE leads SET status = ? WHERE id = ?", (status, lead_id))
        self.db.commit()
        return self.get(lead_id)

    def recent(self, limit: int = 10) -> list[Lead]:
        rows = self.db.execute("SELECT * FROM leads ORDER BY id DESC LIMIT ?", (limit,)).fetchall()
        return [self._row(r) for r in rows]

    def last_lead_time(self, user_id: int) -> datetime | None:
        row = self.db.execute(
            "SELECT created_at FROM leads WHERE user_id = ? ORDER BY id DESC LIMIT 1", (user_id,)
        ).fetchone()
        # fromisoformat reads both the current "...HH:MM:SS" and older "...HH:MM" rows
        return datetime.fromisoformat(row["created_at"]) if row else None

    def stats(self) -> dict:
        total = self.db.execute("SELECT COUNT(*) FROM leads").fetchone()[0]
        week_ago = (datetime.now() - timedelta(days=7)).strftime("%Y-%m-%d %H:%M")
        week = self.db.execute("SELECT COUNT(*) FROM leads WHERE created_at >= ?", (week_ago,)).fetchone()[0]
        by_status = dict(self.db.execute("SELECT status, COUNT(*) FROM leads GROUP BY status").fetchall())
        by_service = self.db.execute(
            "SELECT service, COUNT(*) AS n FROM leads GROUP BY service ORDER BY n DESC"
        ).fetchall()
        return {"total": total, "week": week, "by_status": by_status,
                "by_service": [(r[0], r[1]) for r in by_service]}

    def export_xlsx(self, path: Path) -> Path:
        leads = [self._row(r) for r in self.db.execute("SELECT * FROM leads ORDER BY id").fetchall()]
        wb = Workbook()
        ws = wb.active
        ws.title = "Leads"
        ws.append(HEADERS)
        for col, width in enumerate(WIDTHS, 1):
            cell = ws.cell(row=1, column=col)
            cell.fill = PatternFill("solid", fgColor="1F2A44")
            cell.font = Font(bold=True, color="FFFFFF")
            ws.column_dimensions[get_column_letter(col)].width = width
        for lead in leads:
            row = list(astuple(lead))
            row[-1] = STATUSES.get(lead.status, lead.status)
            ws.append(row)
            for cell in ws[ws.max_row]:
                # Customer text such as "=HYPERLINK(...)" must stay text, not become a live formula.
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    cell.data_type = "s"
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(path)
        return path


class SheetsMirror:
    """Copies every lead into a Google Sheet and keeps the status column in sync.

    Needs a Google service-account key (JSON) and a sheet shared with that account's email.
    """

    def __init__(self, sheet_id: str, credentials_path: str):
        import gspread  # imported lazily so the bot runs without Google libraries configured

        client = gspread.service_account(filename=credentials_path)
        self.ws = client.open_by_key(sheet_id).sheet1
        header = self.ws.row_values(1)
        if not header and not self.ws.get_all_values():
            self.ws.update(range_name="A1", values=[HEADERS])  # an empty sheet: create the header row
        elif header != HEADERS:
            # Never write into a sheet that already holds other data; the bot keeps working without the mirror.
            raise RuntimeError("the first tab of the Google Sheet already has other data; use an empty sheet")
        log.info("Google Sheets mirror connected: %s", self.ws.spreadsheet.title)

    @staticmethod
    def _values(lead: Lead) -> list:
        values = list(astuple(lead))
        values[-1] = STATUSES.get(lead.status, lead.status)
        return values

    def append(self, lead: Lead) -> None:
        self.ws.append_row(self._values(lead), value_input_option="RAW")

    def update_status(self, lead: Lead) -> None:
        cell = self.ws.find(str(lead.id), in_column=1)
        if cell is None:
            self.append(lead)
            return
        status_col = [f.name for f in fields(Lead)].index("status") + 1
        self.ws.update_cell(cell.row, status_col, STATUSES.get(lead.status, lead.status))
