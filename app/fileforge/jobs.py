"""Upload storage + background conversion queue."""
from __future__ import annotations

import shutil
import threading
import time
import uuid
import zipfile
from pathlib import Path

from . import config, convert, kinds


class Upload:
    def __init__(self, name: str, path: Path):
        self.id = uuid.uuid4().hex[:12]
        self.name = name
        self.path = path
        self.size = path.stat().st_size
        self.ext = kinds.ext_of(name) or kinds.ext_of(str(path))

    def as_dict(self):
        return {
            "id": self.id,
            "name": self.name,
            "size": self.size,
            "ext": self.ext,
            "category": kinds.category_of(self.ext),
            "label": kinds.LABELS.get(self.ext, self.ext.upper() or "?"),
            "targets": kinds.targets_for(self.ext),
        }


class JobItem:
    def __init__(self, upload: Upload, target: str):
        self.upload = upload
        self.target = target
        self.state = "queued"      # queued | running | done | error
        self.error = ""
        self.warnings: list[str] = []
        self.outputs: list[Path] = []
        self.folder: Path | None = None
        self.started = time.time()
        self.finished: float | None = None

    def as_dict(self):
        return {
            "id": self.upload.id,
            "name": self.upload.name,
            "target": self.target,
            "state": self.state,
            "error": self.error,
            "warnings": self.warnings,
            "outputs": [{"name": p.name, "size": p.stat().st_size} for p in self.outputs if p.exists()],
            "elapsed": round((self.finished or time.time()) - self.started, 1),
        }


class Job:
    def __init__(self, items: list[JobItem], workdir: Path):
        self.id = uuid.uuid4().hex[:10]
        self.items = items
        self.dir = workdir / self.id
        self.dir.mkdir(parents=True, exist_ok=True)
        self.created = time.time()
        self.status = "running"
        self.message = ""

    def as_dict(self):
        done = sum(1 for i in self.items if i.state in ("done", "error"))
        return {
            "id": self.id,
            "status": self.status,
            "progress": int(done / max(len(self.items), 1) * 100),
            "message": self.message,
            "items": [i.as_dict() for i in self.items],
            "finished": self.status in ("done", "error"),
        }

    def run(self):
        try:
            for item in self.items:
                item.state = "running"
                item.folder = self.dir / item.upload.id
                item.folder.mkdir(parents=True, exist_ok=True)
                # convert a copy that keeps the user's original filename
                src_copy = item.folder / item.upload.name
                shutil.copyfile(item.upload.path, src_copy)
                self.message = f"{item.upload.name} → {item.target.upper()}"
                try:
                    item.outputs = convert.convert_file(
                        src_copy, item.target, item.folder,
                        progress=lambda m: setattr(self, "message", m),
                        warn=item.warnings.append,
                    )
                    item.state = "done"
                except Exception as exc:
                    item.state = "error"
                    item.error = str(exc)
                finally:
                    item.finished = time.time()
            ok = [i for i in self.items if i.state == "done"]
            self.status = "done" if ok else "error"
            self.message = "" if ok else (self.items[0].error if self.items else "")
        except Exception as exc:  # safety net
            self.status = "error"
            self.message = str(exc)


class Store:
    def __init__(self):
        config.ensure_dirs()
        self.uploads: dict[str, Upload] = {}
        self.jobs: dict[str, Job] = {}
        self.lock = threading.Lock()
        self.upload_dir = config.work_dir() / "uploads"
        self.job_dir = config.work_dir() / "jobs"
        self.upload_dir.mkdir(parents=True, exist_ok=True)
        self.job_dir.mkdir(parents=True, exist_ok=True)
        self.cleanup()

    # ---------------------------------------------------------------- uploads
    def add_upload(self, name: str, data: bytes) -> Upload:
        safe = Path(name).name.replace("/", "_").replace("\\", "_")
        suffix = ("." + kinds.ext_of(safe)) if kinds.ext_of(safe) else ""
        stored = self.upload_dir / (uuid.uuid4().hex + suffix)
        stored.write_bytes(data)
        up = Upload(safe, stored)
        with self.lock:
            self.uploads[up.id] = up
        return up

    def get_upload(self, uid: str) -> Upload | None:
        return self.uploads.get(uid)

    # ------------------------------------------------------------------- jobs
    def start_job(self, pairs: list[tuple[str, str]]) -> Job:
        items = []
        for uid, target in pairs:
            up = self.uploads.get(uid)
            if not up:
                raise KeyError(uid)
            items.append(JobItem(up, target))
        job = Job(items, self.job_dir)
        with self.lock:
            self.jobs[job.id] = job
        threading.Thread(target=job.run, daemon=True).start()
        return job

    def get_job(self, jid: str) -> Job | None:
        return self.jobs.get(jid)

    # -------------------------------------------------------------- downloads
    def item_file(self, job: Job, index: int) -> Path | None:
        if index < 0 or index >= len(job.items):
            return None
        item = job.items[index]
        if len(item.outputs) == 1:
            return item.outputs[0]
        if len(item.outputs) > 1:
            return self._zip(item.outputs, job.dir / f"{item.upload.id}-all.zip")
        return None

    def job_zip(self, job: Job) -> Path | None:
        files = [p for i in job.items for p in i.outputs]
        if not files:
            return None
        return self._zip(files, job.dir / f"{job.id}-all.zip")

    @staticmethod
    def _zip(files: list[Path], target: Path) -> Path:
        with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zf:
            used = set()
            for f in files:
                name = f.name
                base, ext = f.stem, f.suffix
                n = 2
                while name in used:
                    name = f"{base}-{n}{ext}"
                    n += 1
                used.add(name)
                zf.write(f, name)
        return target

    # -------------------------------------------------------------- housekeeping
    def cleanup(self, max_age_hours: float = 6.0):
        cutoff = time.time() - max_age_hours * 3600
        for base in (self.upload_dir, self.job_dir):
            if not base.exists():
                continue
            for child in base.iterdir():
                try:
                    if child.stat().st_mtime < cutoff:
                        shutil.rmtree(child, ignore_errors=True) if child.is_dir() else child.unlink()
                except Exception:
                    pass
