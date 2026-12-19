import os
import re
import json
from datetime import datetime
from template_config import RUNS_DIR


def make_safe_filename(text: str) -> str:
    clean = re.sub(r"[^a-zA-Z0-9]+", "_", text.strip().lower()).strip("_")
    return clean[:45] or "presentation"


class RunTracker:
    def __init__(self, topic: str, existing_dir: str | None = None):
        if existing_dir:
            self.run_dir = existing_dir
            self.safe_name = os.path.basename(existing_dir)
        else:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            self.safe_name = make_safe_filename(topic)
            self.run_dir = os.path.join(RUNS_DIR, f"{timestamp}_{self.safe_name}")

        self.images_dir = os.path.join(self.run_dir, "images")
        self.charts_dir = os.path.join(self.run_dir, "charts")
        os.makedirs(self.images_dir, exist_ok=True)
        os.makedirs(self.charts_dir, exist_ok=True)

        self.log_path = os.path.join(self.run_dir, "backend_log.json")
        self.log_data = {
            "topic": topic,
            "run_dir": self.run_dir,
            "started_at": datetime.now().isoformat(timespec="seconds"),
            "events": [],
        }
        self._flush_log()

    def log_event(self, step: str, status: str, details: dict | None = None):
        entry = {
            "time": datetime.now().isoformat(timespec="seconds"),
            "step": step,
            "status": status,
            "details": details or {},
        }
        self.log_data["events"].append(entry)
        self._flush_log()

    def save_json(self, filename: str, data: dict) -> str:
        path = os.path.join(self.run_dir, filename)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        return path

    def get_pptx_path(self) -> str:
        return os.path.join(self.run_dir, f"{self.safe_name}.pptx")

    def _flush_log(self):
        with open(self.log_path, "w", encoding="utf-8") as f:
            json.dump(self.log_data, f, indent=2, ensure_ascii=False)