"""Local draft persistence and publication of complete revision directories."""
import json
import os
import re
import tempfile
import time
import uuid
from contextlib import contextmanager
from dataclasses import asdict
from decimal import Decimal
from pathlib import Path

from .core import Invoice, LineItem, ProcessResult, USER_DIR
from .excel_writer import write_workbook, export_pdf_and_check
from .output_paths import validate_output_paths, layout_pdf_path


def _encode(value):
    if isinstance(value, Decimal):
        return {"$decimal": str(value)}
    if isinstance(value, Path):
        return str(value)
    raise TypeError(type(value).__name__)


def _decode(obj):
    return Decimal(obj["$decimal"]) if set(obj) == {"$decimal"} else obj


class Batch:
    def __init__(self, folder):
        self._folder = folder
        self.name = folder.name
        self.output_dir = ""
        self.preferred_root = ""
        self.sequence = 0
        self.result = ProcessResult()

    @property
    def job_id(self):
        return self._folder.name

    @classmethod
    def create(cls, store=None):
        parent = Path(store or USER_DIR / "jobs")
        parent.mkdir(parents=True, exist_ok=True)
        folder = parent / uuid.uuid4().hex
        folder.mkdir()
        batch = cls(folder)
        batch.save()
        return batch

    @classmethod
    def load(cls, job_id, store=None):
        if not re.fullmatch("[0-9a-f]{32}", job_id):
            raise ValueError("无效批次 ID")
        batch = cls(Path(store or USER_DIR / "jobs") / job_id)
        state = json.loads((batch._folder / "state.json").read_text("utf-8"), object_hook=_decode)
        if state["job_id"] != job_id:
            raise ValueError("批次状态与目录不符")
        data = state["result"]
        invoices = []
        for record in data["invoices"]:
            record["items"] = [LineItem(**item) for item in record["items"]]
            invoices.append(Invoice(**record))
        data["input_files"] = [Path(p) for p in data["input_files"]]
        data["invoices"] = invoices
        batch.result = ProcessResult(**data)
        batch.name, batch.output_dir, batch.sequence = state["name"], state["output_dir"], state["sequence"]
        batch.preferred_root = state["preferred_root"]
        return batch

    @contextmanager
    def _lock(self):
        lock = self._folder / "edit.lock"
        with lock.open("x"):
            pass
        try:
            state = self._folder / "state.json"
            if state.exists() and json.loads(state.read_text("utf-8"))["sequence"] != self.sequence:
                raise ValueError("批次已被其他窗口修改，请重新打开批次")
            yield
        finally:
            lock.unlink()

    def _save(self):
        data = dict(job_id=self.job_id, sequence=self.sequence + 1, name=self.name,
                    output_dir=self.output_dir, preferred_root=self.preferred_root, result=asdict(self.result))
        result = data["result"]
        result["input_files"] = [str(Path(p).resolve()) for p in result["input_files"]]
        for record in result["invoices"]:
            for key in ("source_file", "image_path"):
                if record[key]:
                    record[key] = str(Path(record[key]).resolve())
        tmp = self._folder / "state.tmp"
        try:
            tmp.write_text(json.dumps(data, ensure_ascii=False, default=_encode), "utf-8")
            os.replace(tmp, self._folder / "state.json")
            self.sequence += 1
        finally:
            tmp.unlink(missing_ok=True)

    def save(self):
        with self._lock():
            self._save()

    def revisions(self):
        if not self.output_dir:
            return []
        return sorted((p for p in Path(self.output_dir).iterdir()
                       if re.fullmatch(r"r[0-9]+", p.name) and (p / "revision.json").is_file()),
                      key=lambda p: int(p.name[1:]))

    def publish(self, root, *, json_data=None, check_pdf=False):
        with self._lock():
            dest = Path(root).resolve() / self.job_id
            if self.output_dir and Path(self.output_dir) != dest:
                raise ValueError("该批次已绑定输出根目录")
            if not self.output_dir:
                dest.parent.mkdir(parents=True, exist_ok=True)
                dest.mkdir()  # Never adopt a pre-existing directory with this ID.
                self.output_dir = str(dest)
                marker = dest / "job.id"
                try:
                    marker.write_text(self.job_id, encoding="ascii")
                    self._save()
                except BaseException:
                    self.output_dir = ""
                    marker.unlink(missing_ok=True)
                    dest.rmdir()
                    raise
            else:
                if dest.is_symlink() or (dest / "job.id").read_text("ascii") != self.job_id:
                    raise ValueError("批次输出目录身份不符")
                self._save()
            revisions = self.revisions()
            n = int(revisions[-1].name[1:]) + 1 if revisions else 1
            revision = f"r{n:03d}"
            final = dest / revision
            if final.exists():
                raise FileExistsError(f"版本路径已存在：{final}")
            filename = f"Invoice2RKD_{revision}.xls"
            with tempfile.TemporaryDirectory(dir=dest, prefix=".pending-") as scratch:
                stage = Path(scratch) / revision
                stage.mkdir()
                book = stage / filename
                sources = [*self.result.input_files, *(v.source_file for v in self.result.invoices)]
                validate_output_paths({"XLS": final / filename}, sources)
                write_workbook(self.result.invoices, book)
                if json_data is not None:
                    (stage / book.with_suffix(".json").name).write_text(json.dumps(
                        dict(json_data, job_id=self.job_id, revision=revision),
                        ensure_ascii=False, default=float), "utf-8")
                if check_pdf:
                    ok, msg = export_pdf_and_check(book, layout_pdf_path(book), protected_inputs=sources)
                    if not ok:
                        raise ValueError(msg)
                details = [dict(page=i.page, invoice_number=i.invoice_number,
                                invoice_date=i.invoice_date, arrival_date=i.arrival_date,
                                stock_date=i.stock_date, sources=i.date_sources,
                                anchor=i.estimate_anchor, confirmed=i.estimates_confirmed)
                           for i in self.result.invoices]
                (stage / "revision.json").write_text(json.dumps(dict(job_id=self.job_id,
                    revision=revision, name=self.name, dates=details), ensure_ascii=False), "utf-8")
                # Windows can briefly hold handles on the newly written files.
                for attempt in range(5):
                    try:
                        stage.rename(final)
                        break
                    except PermissionError as exc:
                        if attempt == 4 or getattr(exc, "winerror", None) not in (5, 32, 33) or final.exists():
                            raise
                        time.sleep(0.05 * 2 ** attempt)
            return final / filename
