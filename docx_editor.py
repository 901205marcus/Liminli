from __future__ import annotations

import re
from copy import deepcopy
from datetime import date, datetime
from typing import Optional

from docx import Document

from .config import AssistantConfig
from .models import ActionType, ApplyResult, ScheduleAction
from .parser import normalize_date, normalize_time

WEEKDAY_MAP = "一二三四五六日"


def cell_text(cell) -> str:
    return "\n".join(p.text.strip() for p in cell.paragraphs).strip()


def row_texts(table, row_idx: int) -> list[str]:
    return [cell_text(c) for c in table.rows[row_idx].cells]


def clear_cell(cell) -> None:
    for p in cell.paragraphs:
        for run in p.runs:
            run.text = ""
    if not cell.paragraphs:
        cell.add_paragraph("")


def set_cell_text(cell, text: str) -> None:
    clear_cell(cell)
    text = str(text)
    if cell.paragraphs:
        paragraph = cell.paragraphs[0]
        if paragraph.runs:
            paragraph.runs[0].text = text
        else:
            paragraph.add_run(text)
    else:
        cell.add_paragraph(text)


class ScheduleDocEditor:
    def __init__(self, doc: Document, config: AssistantConfig):
        self.doc = doc
        self.config = config
        if not doc.tables:
            raise ValueError("這個 Word 檔沒有表格")
        self.table = doc.tables[0]

    @classmethod
    def from_path(cls, path: str, config: AssistantConfig) -> "ScheduleDocEditor":
        return cls(Document(path), config)

    def save(self, output_path: str) -> None:
        self.doc.save(output_path)

    def detect_document_year(self) -> int:
        texts = [p.text for p in self.doc.paragraphs]
        for row in self.table.rows:
            for cell in row.cells:
                texts.append(cell_text(cell))

        merged = "\n".join(texts)
        match = re.search(r"(20\d{2})年", merged)
        if match:
            return int(match.group(1))
        if self.config.default_year:
            return self.config.default_year
        return datetime.now().year

    def header_text(self, month: int, day_value: int) -> str:
        target = date(self.detect_document_year(), month, day_value)
        weekday = WEEKDAY_MAP[target.weekday()]
        return f"{month}/{day_value}({weekday})"

    def is_day_header_text(self, text: str) -> bool:
        return bool(re.search(r"\d{1,2}/\d{1,2}\(", text.strip()))

    def find_day_row(self, date_keyword: str) -> Optional[int]:
        date_keyword = normalize_date(date_keyword)
        for i in range(len(self.table.rows)):
            merged = " | ".join(row_texts(self.table, i))
            if date_keyword in merged and self.is_day_header_text(merged):
                return i
        return None

    def find_next_day_row(self, start_row: int) -> int:
        for i in range(start_row + 1, len(self.table.rows)):
            merged = " | ".join(row_texts(self.table, i))
            if self.is_day_header_text(merged):
                return i
        return len(self.table.rows)

    def find_time_row_in_day(self, day_row: int, time_keyword: str) -> Optional[int]:
        end_row = self.find_next_day_row(day_row)
        wanted = normalize_time(time_keyword)
        for i in range(day_row + 1, end_row):
            for text in row_texts(self.table, i):
                if normalize_time(text) == wanted:
                    return i
        return None

    def is_blank_schedule_row(self, row_idx: int) -> bool:
        texts = row_texts(self.table, row_idx)
        if self.is_day_header_text(" | ".join(texts)):
            return False
        joined = "".join(texts).strip()
        if not joined:
            return True
        non_empty_count = sum(1 for text in texts if text.strip())
        return non_empty_count <= 1

    def find_blank_row_in_day(self, day_row: int) -> Optional[int]:
        end_row = self.find_next_day_row(day_row)
        for i in range(day_row + 1, end_row):
            if self.is_blank_schedule_row(i):
                return i
        return None

    def insert_row_before(self, row_idx: int, template_row_idx: Optional[int] = None) -> int:
        if template_row_idx is None:
            template_row_idx = max(0, row_idx - 1)
        new_tr = deepcopy(self.table.rows[template_row_idx]._tr)
        ref_tr = self.table.rows[row_idx]._tr
        ref_tr.addprevious(new_tr)
        for i in range(len(self.table.rows)):
            if self.table.rows[i]._tr is new_tr:
                return i
        raise RuntimeError("插入列失敗")

    def append_new_day_block(self, date_text: str) -> int:
        month, day_value = [int(x) for x in normalize_date(date_text).split("/")]
        header_text = self.header_text(month, day_value)

        header_row = self.table.add_row()
        for cell in header_row.cells:
            set_cell_text(cell, "")
        target_cell = header_row.cells[1] if len(header_row.cells) > 1 else header_row.cells[0]
        set_cell_text(target_cell, header_text)

        for _ in range(3):
            row = self.table.add_row()
            for cell in row.cells:
                set_cell_text(cell, "")
        return len(self.table.rows) - 4

    def ensure_day_exists(self, date_text: str) -> int:
        row = self.find_day_row(date_text)
        if row is not None:
            return row
        if not self.config.allow_append_new_day:
            raise ValueError(f"找不到日期 {date_text}，且目前不允許自動建立日期")
        return self.append_new_day_block(date_text)

    def delete_day_block(self, date_text: str) -> bool:
        day_row = self.find_day_row(date_text)
        if day_row is None:
            return False
        next_day_row = self.find_next_day_row(day_row)
        for tr in [self.table.rows[i]._tr for i in range(day_row, next_day_row)]:
            self.table._tbl.remove(tr)
        return True

    def add_schedule(self, action: ScheduleAction) -> str:
        day_row = self.ensure_day_exists(action.date)
        time_text = normalize_time(action.time or "")

        if time_text:
            existing_row = self.find_time_row_in_day(day_row, time_text)
            if existing_row is not None:
                row = self.table.rows[existing_row]
                self._fill_schedule_row(row, action)
                return f"已覆蓋 {action.date} {time_text}"

        blank_row = self.find_blank_row_in_day(day_row)
        if blank_row is not None:
            self._fill_schedule_row(self.table.rows[blank_row], action)
            return f"已加入 {action.date}"

        next_day_row = self.find_next_day_row(day_row)
        template_row_idx = max(day_row + 1, next_day_row - 1)
        inserted_idx = self.insert_row_before(next_day_row, template_row_idx)
        row = self.table.rows[inserted_idx]
        for cell in row.cells:
            clear_cell(cell)
        self._fill_schedule_row(row, action)
        return f"已插入 {action.date}"

    def _fill_schedule_row(self, row, action: ScheduleAction) -> None:
        if len(row.cells) > 1:
            set_cell_text(row.cells[1], action.time or "")
        if len(row.cells) > 2:
            set_cell_text(row.cells[2], action.event)
        if len(row.cells) > 3:
            set_cell_text(
                row.cells[3],
                action.address or self.config.blank_address_placeholder,
            )
        if len(row.cells) > 4:
            set_cell_text(
                row.cells[4],
                action.note or self.config.blank_note_placeholder,
            )

    def delete_schedule(self, action: ScheduleAction) -> bool:
        day_row = self.find_day_row(action.date)
        if day_row is None:
            return False
        time_row = self.find_time_row_in_day(day_row, action.time or "")
        if time_row is None:
            return False
        row = self.table.rows[time_row]
        for index in range(1, min(5, len(row.cells))):
            set_cell_text(row.cells[index], "")
        return True

    def prune_past_days(self, today: date) -> list[str]:
        removed: list[str] = []
        year = self.detect_document_year()
        current_rows = len(self.table.rows) - 1
        while current_rows >= 0:
            texts = row_texts(self.table, current_rows)
            merged = " | ".join(texts)
            match = re.search(r"(\d{1,2})/(\d{1,2})\(", merged)
            if match:
                month = int(match.group(1))
                day_value = int(match.group(2))
                row_date = date(year, month, day_value)
                if row_date < today:
                    removed.append(f"{month}/{day_value}")
                    self.delete_day_block(f"{month}/{day_value}")
            current_rows -= 1
        removed.reverse()
        return removed

    def apply_actions(
        self,
        actions: list[ScheduleAction],
        approved_indexes: Optional[set[int]] = None,
    ) -> ApplyResult:
        result = ApplyResult()
        approved_indexes = approved_indexes or set(range(len(actions)))
        for index, action in enumerate(actions):
            if index not in approved_indexes:
                result.skipped.append(action)
                result.messages.append(f"略過 {action.date} {action.event or action.time}")
                continue

            if action.action == ActionType.ADD:
                result.messages.append(self.add_schedule(action))
                result.applied.append(action)
            elif action.action == ActionType.DELETE:
                ok = self.delete_schedule(action)
                result.messages.append(
                    f"已刪除 {action.date} {action.time}" if ok else f"找不到 {action.date} {action.time}"
                )
                if ok:
                    result.applied.append(action)
                else:
                    result.skipped.append(action)
            elif action.action == ActionType.DELETE_DAY:
                ok = self.delete_day_block(action.date)
                result.messages.append(
                    f"已刪除整天 {action.date}" if ok else f"找不到日期 {action.date}"
                )
                if ok:
                    result.applied.append(action)
                else:
                    result.skipped.append(action)
        return result
