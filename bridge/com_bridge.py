"""Excel COM bridge for MyWorkBench.

Speaks newline-delimited JSON on stdin/stdout. Electron main process owns this
process and maps each request id to a pending promise.

Workbooks are opened READ-ONLY by default so external processes (AI tools,
another Excel instance) can freely read and write the file. A cell edit
temporarily acquires write access via ChangeFileAccess, saves, then releases
it back to read-only. External writes are detected through a disk-file
signature and the read-only view is reopened automatically.
"""

import datetime
import hashlib
import json
import os
import queue
import sys
import threading
import time

import pythoncom
import win32com.client

MAX_ROWS = 5000
MAX_COLS = 200
POLL_INTERVAL = 0.5
SUPPRESS_SECONDS = 0.6
MAX_HASH_BYTES = 32 * 1024 * 1024

XL_READ_ONLY = 3
XL_READ_WRITE = 2
XL_VALIDATE_LIST = 3


def column_letter(index):
    letters = ''
    while index > 0:
        index, remainder = divmod(index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def normalize(value):
    if value is None:
        return ''
    if isinstance(value, bool):
        return 'TRUE' if value else 'FALSE'
    if isinstance(value, (datetime.datetime, datetime.date)):
        if isinstance(value, datetime.date) and not isinstance(value, datetime.datetime):
            value = datetime.datetime(value.year, value.month, value.day)
        if value.hour == 0 and value.minute == 0 and value.second == 0:
            return value.strftime('%Y-%m-%d')
        return value.strftime('%Y-%m-%d %H:%M:%S')
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def disk_signature(path):
    """Cheap but reliable fingerprint of the file on disk."""
    stat = os.stat(path)
    base = f'{stat.st_size}|{stat.st_mtime_ns}'
    if stat.st_size > MAX_HASH_BYTES:
        return base
    digest = hashlib.md5()
    with open(path, 'rb') as handle:
        digest.update(handle.read())
    return f'{base}|{digest.hexdigest()}'


def file_is_locked(path):
    """True when another process holds the file exclusively (e.g. open in Excel)."""
    try:
        with open(path, 'r+b'):
            return False
    except PermissionError:
        return True


def state_log_path(path):
    """Sidecar JSONL next to the workbook, e.g. 股票分析结论.state-log.jsonl."""
    return os.path.splitext(path)[0] + '.state-log.jsonl'


def read_ae_snapshot(workbook):
    """Read columns A-E of every sheet into {sheet: {row: [5 values]}}.

    Used only to detect changes to user-owned cells (name/code/status/cost/qty).
    Read from the workbook's in-memory view; callers take a fresh snapshot after
    every reload/write so the stored copy always mirrors what we last saw on disk.
    """
    snapshot = {}
    for i in range(1, workbook.Worksheets.Count + 1):
        sheet = workbook.Worksheets(i)
        name = sheet.Name
        used = sheet.UsedRange
        if used is None or used.Rows.Count <= 0:
            snapshot[name] = {}
            continue
        max_row = min(used.Row + used.Rows.Count - 1, MAX_ROWS + 1)
        cell_range = sheet.Range(sheet.Cells(1, 1), sheet.Cells(max_row, 5))
        raw = cell_range.Value
        if raw is None:
            rows = []
        elif isinstance(raw, tuple) and raw and isinstance(raw[0], tuple):
            rows = [list(row) for row in raw]
        else:
            rows = [[raw]]
        snapshot[name] = {
            idx + 1: [normalize(v) for v in rows[idx]]
            for idx in range(len(rows))
            if idx + 1 >= 1
        }
    return snapshot


def diff_ae(old, new):
    """Return a flat list of changed A-E cells between two snapshots."""
    changes = []
    for sheet, rows in new.items():
        old_rows = old.get(sheet, {})
        for row, values in rows.items():
            old_values = old_rows.get(row, [])
            for col, value in enumerate(values):
                before = old_values[col] if col < len(old_values) else None
                if before != value:
                    changes.append({
                        'sheet': sheet,
                        'row': row,
                        'col': column_letter(col + 1),
                        'old': before,
                        'new': value,
                    })
    return changes


class Bridge:
    def __init__(self):
        self.books = {}
        self.app = None
        self.suppress_until = {}
        self.ae_snapshots = {}  # book_id -> A-E snapshot (for change auditing)

    def append_state_log(self, entry, changes, source):
        """Append A-E changes to the sidecar JSONL (append-only, utf-8)."""
        if not changes:
            return
        record = {
            'ts': datetime.datetime.now().isoformat(timespec='seconds'),
            'file': os.path.basename(entry['path']),
            'source': source,
            'changes': changes,
        }
        try:
            with open(state_log_path(entry['path']), 'a', encoding='utf-8') as handle:
                handle.write(json.dumps(record, ensure_ascii=False, default=str) + '\n')
        except Exception as exc:
            self.emit('bridgeError', {'message': f'状态日志写入失败: {exc}'})

    def audit_ae(self, book_id, entry, workbook, source):
        """Compare current A-E with stored snapshot, log diffs, refresh snapshot."""
        current = read_ae_snapshot(workbook)
        previous = self.ae_snapshots.get(book_id, {})
        changes = diff_ae(previous, current)
        self.append_state_log(entry, changes, source)
        self.ae_snapshots[book_id] = current
        return changes

    def send(self, payload):
        # ASCII-only JSON keeps the stdio channel stable regardless of the
        # child process console code page (cp936 on a Chinese Windows host).
        sys.stdout.write(json.dumps(payload, ensure_ascii=True, default=str) + '\n')
        sys.stdout.flush()

    def emit(self, event, data):
        self.send({'event': event, **data})

    def ensure_app(self, visible=False):
        if self.app is None:
            self.app = win32com.client.DispatchEx('Excel.Application')
            self.app.Visible = bool(visible)
            self.app.DisplayAlerts = False
            self.app.AskToUpdateLinks = False
            self.app.EnableEvents = True
        return self.app

    def open(self, params):
        file_path = os.path.abspath(params['path'])
        if not os.path.isfile(file_path):
            raise FileNotFoundError(file_path)
        for book_id, entry in self.books.items():
            if os.path.normcase(entry['path']) == os.path.normcase(file_path):
                return self.describe(book_id, entry)

        app = self.ensure_app(False)
        workbook = app.Workbooks.Open(file_path, UpdateLinks=0, ReadOnly=True)
        book_id = file_path
        entry = {
            'path': file_path,
            'workbook': workbook,
            'signature': disk_signature(file_path),
            'active_sheet': workbook.ActiveSheet.Name,
        }
        self.books[book_id] = entry
        self.suppress_until[book_id] = time.time() + SUPPRESS_SECONDS
        # Baseline A-E snapshot: opening is not a change, so seed without auditing.
        self.ae_snapshots[book_id] = read_ae_snapshot(workbook)
        return self.describe(book_id, entry)

    def describe(self, book_id, entry):
        workbook = entry['workbook']
        sheets = [workbook.Worksheets(i + 1).Name for i in range(workbook.Worksheets.Count)]
        return {
            'id': book_id,
            'name': os.path.basename(entry['path']),
            'path': entry['path'],
            'sheets': sheets,
            'activeSheet': entry.get('active_sheet') or workbook.ActiveSheet.Name,
        }

    def get_book(self, book_id):
        if book_id not in self.books:
            raise KeyError(f'工作簿未打开: {book_id}')
        return self.books[book_id]

    def reload(self, entry):
        """Reopen the read-only view after the file changed on disk."""
        previous = entry.get('active_sheet')
        try:
            entry['workbook'].Close(SaveChanges=False)
        except Exception:
            pass
        app = self.ensure_app(False)
        workbook = app.Workbooks.Open(entry['path'], UpdateLinks=0, ReadOnly=True)
        entry['workbook'] = workbook
        entry['signature'] = disk_signature(entry['path'])
        if previous:
            try:
                workbook.Worksheets(previous).Activate()
                entry['active_sheet'] = previous
            except Exception:
                entry['active_sheet'] = workbook.ActiveSheet.Name
        else:
            entry['active_sheet'] = workbook.ActiveSheet.Name
        return workbook

    def reopen_readonly(self, entry, previous_sheet=None):
        """Close the current view and (re)open a fresh read-only view."""
        try:
            entry['workbook'].Close(SaveChanges=False)
        except Exception:
            pass
        app = self.ensure_app(False)
        workbook = app.Workbooks.Open(entry['path'], UpdateLinks=0, ReadOnly=True)
        entry['workbook'] = workbook
        entry['signature'] = disk_signature(entry['path'])
        sheet = previous_sheet or entry.get('active_sheet')
        if sheet:
            try:
                workbook.Worksheets(sheet).Activate()
                entry['active_sheet'] = sheet
            except Exception:
                entry['active_sheet'] = workbook.ActiveSheet.Name
        else:
            entry['active_sheet'] = workbook.ActiveSheet.Name
        return workbook

    def write_transaction(self, entry, edit):
        """Temporarily acquire write access, run `edit`, save, then release.

        We deliberately do NOT use Workbook.ChangeFileAccess to toggle read-write
        / read-only on the long-lived workbook: repeated toggling invalidates the
        COM object (RPC_E_DISCONNECTED, -2147417848) and the next write fails with
        "object disconnected from its clients". Instead each write closes the
        read-only view, opens a BRAND-NEW writable workbook, edits + saves, closes
        it, and reopens a fresh read-only view. The file is never held longer than
        the edit itself, so external processes (AI tools, Excel) stay unblocked.
        """
        path = entry['path']
        if file_is_locked(path):
            raise RuntimeError('文件正被其他程序占用，暂时无法写入')
        previous_sheet = entry.get('active_sheet')
        try:
            entry['workbook'].Close(SaveChanges=False)
        except Exception:
            pass
        app = self.ensure_app(False)
        try:
            writable = app.Workbooks.Open(path, UpdateLinks=0, ReadOnly=False)
        except Exception as exc:
            # Most likely another process grabbed the file; restore a read-only
            # view so the app stays usable, then fail fast with a clear message.
            self.reopen_readonly(entry, previous_sheet)
            raise RuntimeError('文件正被其他程序占用，暂时无法写入') from exc
        try:
            result = edit(writable, entry)
            writable.Save()
        finally:
            try:
                writable.Close(SaveChanges=False)
            except Exception:
                pass
            self.reopen_readonly(entry, previous_sheet)
        # Audit A-E right after our own write (source=workbench). If an external
        # writer changed A-E during the window, it shows up here too.
        self.audit_ae(path, entry, entry['workbook'], 'workbench')
        return result

    def read(self, params):
        entry = self.get_book(params['id'])
        sheet_name = params.get('sheet') or entry.get('active_sheet') or entry['workbook'].ActiveSheet.Name
        worksheet = entry['workbook'].Worksheets(sheet_name)
        used = worksheet.UsedRange
        if used is None or used.Rows.Count <= 0:
            entry['active_sheet'] = sheet_name
            return {'columns': [], 'rows': [], 'sheet': sheet_name}

        max_row = min(used.Row + used.Rows.Count - 1, MAX_ROWS + 1)
        max_col = min(used.Column + used.Columns.Count - 1, MAX_COLS)
        max_col = max(max_col, 1)

        cell_range = worksheet.Range(worksheet.Cells(1, 1), worksheet.Cells(max_row, max_col))
        # Value (not Value2) converts date-formatted cells to datetime objects,
        # while text dates stay strings. Value2 would expose the raw serial
        # number (46366) and break the display in the renderer.
        raw = cell_range.Value

        if raw is None:
            grid = []
        elif isinstance(raw, tuple) and raw and isinstance(raw[0], tuple):
            grid = [list(row) for row in raw]
        else:
            grid = [[raw]]

        header = []
        for col in range(max_col):
            value = normalize(grid[0][col]) if grid and col < len(grid[0]) else ''
            header.append(str(value) if str(value).strip() else column_letter(col + 1))

        rows = []
        for row_index in range(1, len(grid)):
            row = [normalize(value) for value in grid[row_index]]
            if any(str(v).strip() for v in row):
                rows.append(row[:max_col])

        entry['active_sheet'] = sheet_name
        return {'columns': header, 'rows': rows, 'sheet': sheet_name}

    def list_option_columns(self, params):
        """List columns whose cells use an Excel dropdown (data validation list)."""
        entry = self.get_book(params['id'])
        workbook = entry['workbook']
        sheet_name = params.get('sheet') or entry.get('active_sheet') or workbook.ActiveSheet.Name
        worksheet = workbook.Worksheets(sheet_name)
        used = worksheet.UsedRange
        if used is None or used.Rows.Count <= 0:
            return {'sheet': sheet_name, 'columns': []}

        max_col = min(used.Column + used.Columns.Count - 1, MAX_COLS)
        max_col = max(max_col, 1)
        header_row = used.Row
        data_row = header_row + 1 if used.Rows.Count > 1 else header_row
        result = []

        for col in range(1, max_col + 1):
            try:
                validation = worksheet.Cells(data_row, col).Validation
                if int(validation.Type) != XL_VALIDATE_LIST:
                    continue
                if not validation.InCellDropdown:
                    continue
                formula = validation.Formula1 or ''
                options = self.resolve_list_options(workbook, formula)
            except Exception:
                continue
            if not options:
                continue
            header_cell = worksheet.Cells(header_row, col).Value2
            name = str(normalize(header_cell)) if header_cell is not None else column_letter(col)
            result.append({'column': name, 'options': options})

        return {'sheet': sheet_name, 'columns': result}

    def resolve_list_options(self, workbook, formula):
        """Turn Formula1 into a flat list of option strings."""
        if not formula:
            return []
        text = str(formula)
        if text.startswith('='):
            # Range reference, e.g. =选项!$A$1:$A$3 or =MyRange
            reference = text[1:]
            values = []
            try:
                if '!' in reference:
                    sheet_part, range_part = reference.split('!', 1)
                    source = workbook.Worksheets(sheet_part.strip("'"))
                    raw = source.Range(range_part.replace('$', '')).Value2
                else:
                    raw = workbook.Names(reference).RefersToRange.Value2
                if isinstance(raw, tuple):
                    for row in raw:
                        if isinstance(row, tuple):
                            values.extend(row)
                        else:
                            values.append(row)
                elif raw is not None:
                    values.append(raw)
            except Exception:
                return []
            return [str(normalize(v)) for v in values if str(normalize(v)).strip()]
        # Literal comma-separated list
        return [part.strip() for part in text.split(',') if part.strip()]

    def set_cell(self, params):
        book_id = params['id']
        entry = self.get_book(book_id)
        sheet_name = params.get('sheet') or entry.get('active_sheet')
        row = int(params['row'])
        col = int(params['col'])
        value = params.get('value')

        def edit(workbook, current):
            worksheet = workbook.Worksheets(sheet_name)
            worksheet.Cells(row, col).Value = None if value == '' else value
            current['active_sheet'] = sheet_name
            return {'sheet': sheet_name, 'row': row, 'col': col}

        result = self.write_transaction(entry, edit)
        self.suppress_until[book_id] = time.time() + SUPPRESS_SECONDS
        return result

    def save(self, params):
        book_id = params['id']
        entry = self.get_book(book_id)
        # Cell edits are written back immediately, so there is normally nothing
        # pending. Only reload when the file changed on disk externally.
        if disk_signature(entry['path']) != entry['signature']:
            self.reload(entry)
            # An external writer (e.g. the analysis task) changed the file;
            # audit A-E here so clicking "Save Excel" captures who changed status.
            self.audit_ae(book_id, entry, entry['workbook'], 'external')
        self.suppress_until[book_id] = time.time() + SUPPRESS_SECONDS
        return {'saved': True}

    def set_visible(self, params):
        app = self.ensure_app(bool(params.get('visible', False)))
        app.Visible = bool(params.get('visible', False))
        return {'visible': app.Visible}

    def close(self, params):
        book_id = params['id']
        entry = self.get_book(book_id)
        try:
            entry['workbook'].Close(SaveChanges=False)
        except Exception:
            pass
        self.books.pop(book_id, None)
        self.suppress_until.pop(book_id, None)
        if not self.books and self.app is not None:
            try:
                self.app.Quit()
            except Exception:
                pass
            self.app = None
        return {'closed': True}

    def poll_changes(self):
        now = time.time()
        for book_id, entry in list(self.books.items()):
            if now < self.suppress_until.get(book_id, 0):
                continue
            try:
                current = disk_signature(entry['path'])
            except FileNotFoundError:
                self.emit('bridgeError', {'message': f'文件已不存在: {entry["path"]}'})
                continue
            if current == entry['signature']:
                continue
            try:
                self.reload(entry)
                # Audit A-E against the last snapshot BEFORE emitting the change.
                # This records every external writer (sheet-agent file rewrite,
                # legacy script, manual Excel) with old/new values and a timestamp.
                self.audit_ae(book_id, entry, entry['workbook'], 'external')
                self.emit('sheetChanged', {
                    'id': book_id,
                    'sheet': entry['active_sheet'],
                    'address': '',
                    'external': True,
                })
            except Exception as exc:
                self.emit('bridgeError', {'message': f'{book_id}: {exc}'})

    def dispatch(self, message):
        method = message.get('method')
        params = message.get('params') or {}
        handlers = {
            'open': self.open,
            'read': self.read,
            'listOptionColumns': self.list_option_columns,
            'setCell': self.set_cell,
            'save': self.save,
            'setVisible': self.set_visible,
            'close': self.close,
        }
        if method not in handlers:
            raise ValueError(f'未知方法: {method}')
        return handlers[method](params)


bridge = Bridge()


def stdin_reader(inbox):
    for line in sys.stdin:
        try:
            message = json.loads(line)
        except json.JSONDecodeError:
            continue
        inbox.put(message)
    inbox.put(None)


def main():
    inbox = queue.Queue()
    threading.Thread(target=stdin_reader, args=(inbox,), daemon=True).start()
    pythoncom.CoInitialize()
    last_poll = 0.0

    while True:
        if time.time() - last_poll >= POLL_INTERVAL:
            last_poll = time.time()
            bridge.poll_changes()
        try:
            message = inbox.get(timeout=0.02)
        except queue.Empty:
            continue
        if message is None:
            break

        request_id = message.get('id')
        if message.get('method') == '__shutdown':
            bridge.send({'id': request_id, 'ok': True, 'result': {'shutdown': True}})
            break

        try:
            result = bridge.dispatch(message)
            bridge.send({'id': request_id, 'ok': True, 'result': result})
        except Exception as exc:
            bridge.send({'id': request_id, 'ok': False, 'error': f'{type(exc).__name__}: {exc}'})

    try:
        for book_id in list(bridge.books):
            bridge.close({'id': book_id})
    finally:
        pythoncom.CoUninitialize()


if __name__ == '__main__':
    main()
