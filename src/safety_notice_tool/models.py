from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Any
from uuid import uuid4


@dataclass
class HazardItem:
    photo_path: str
    description: str = ""

    @property
    def photo_name(self) -> str:
        return Path(self.photo_path).name


@dataclass
class EditSession:
    project_name: str = ""
    notice_no: str = ""
    contractor: str = ""
    copy_to: str = ""
    supervisor: str = ""
    inspection_date: str = field(default_factory=lambda: date.today().isoformat())
    deadline_date: str = ""
    output_date: str = field(default_factory=lambda: date.today().isoformat())
    output_base_dir: str = ""
    items: list[HazardItem] = field(default_factory=list)
    session_id: str = field(default_factory=lambda: uuid4().hex)

    def to_dict(self) -> dict[str, Any]:
        return {
            "session_id": self.session_id,
            "project_name": self.project_name,
            "notice_no": self.notice_no,
            "contractor": self.contractor,
            "copy_to": self.copy_to,
            "supervisor": self.supervisor,
            "inspection_date": self.inspection_date,
            "deadline_date": self.deadline_date,
            "output_date": self.output_date,
            "output_base_dir": self.output_base_dir,
            "items": [
                {"photo_path": item.photo_path, "description": item.description}
                for item in self.items
            ],
        }
