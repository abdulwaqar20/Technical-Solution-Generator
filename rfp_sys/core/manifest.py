"""Phase 1 - manifest: tracks files, stage status and checkpoints for resume."""
from __future__ import annotations

import hashlib
import json
import os
import tempfile
from datetime import datetime, timezone
from pathlib import Path

# Pipeline stages, in order. Resume skips everything already "done".
STAGES = [
    "ingest",        # Phase 2: parse PDF/DOCX
    "chunk",         # Phase 3: chunk + metadata
    "index",         # Phase 4: BGE-M3 -> Qdrant, BM25
    "requirements",  # Phase 6: requirement extraction
    "generate",      # Phase 6: section generation
    "verify",        # Phase 7: checks
    "export",        # Phase 8: DOCX/PDF
]

PENDING, RUNNING, DONE, FAILED = "pending", "running", "done", "failed"


def _now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


class Manifest:
    def __init__(self, path: Path, data: dict):
        self.path = path
        self.data = data

    # ---------- create / load ----------
    @classmethod
    def create(cls, path: Path, job_id: str, rfp_file: Path, config_snapshot: dict) -> "Manifest":
        data = {
            "job_id": job_id,
            "created_at": _now(),
            "updated_at": _now(),
            "rfp": {
                "file_name": rfp_file.name,
                "sha256": sha256_file(rfp_file),
                "size_bytes": rfp_file.stat().st_size,
            },
            "config": config_snapshot,
            "stages": {s: {"status": PENDING} for s in STAGES},
            "artifacts": {},   # stage -> list of produced files (relative paths)
            "checkpoints": {}, # stage -> free-form progress, e.g. {"done_sections": [...]}
            "errors": [],
        }
        m = cls(path, data)
        m.save()
        return m

    @classmethod
    def load(cls, path: Path) -> "Manifest":
        return cls(path, json.loads(path.read_text(encoding="utf-8")))

    def save(self) -> None:
        """Atomic write so a crash never leaves a half-written manifest."""
        self.data["updated_at"] = _now()
        fd, tmp = tempfile.mkstemp(dir=self.path.parent, suffix=".tmp")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                json.dump(self.data, f, indent=2, ensure_ascii=False)
            os.replace(tmp, self.path)
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)

    # ---------- stage control ----------
    def status(self, stage: str) -> str:
        return self.data["stages"][stage]["status"]

    def is_done(self, stage: str) -> bool:
        return self.status(stage) == DONE

    def start(self, stage: str) -> None:
        st = self.data["stages"][stage]
        st.update(status=RUNNING, started_at=_now())
        st.pop("error", None)
        self.save()

    def complete(self, stage: str, artifacts: list[str] | None = None) -> None:
        st = self.data["stages"][stage]
        st.update(status=DONE, finished_at=_now())
        if artifacts is not None:
            self.data["artifacts"][stage] = artifacts
        self.save()

    def fail(self, stage: str, error: str) -> None:
        self.data["stages"][stage].update(status=FAILED, error=error, finished_at=_now())
        self.data["errors"].append({"stage": stage, "error": error, "at": _now()})
        self.save()

    def next_stage(self) -> str | None:
        """First stage that is not done (running counts as interrupted)."""
        for s in STAGES:
            if not self.is_done(s):
                return s
        return None

    # ---------- checkpoints inside a stage ----------
    def set_checkpoint(self, stage: str, key: str, value) -> None:
        self.data["checkpoints"].setdefault(stage, {})[key] = value
        self.save()

    def get_checkpoint(self, stage: str, key: str, default=None):
        return self.data["checkpoints"].get(stage, {}).get(key, default)
