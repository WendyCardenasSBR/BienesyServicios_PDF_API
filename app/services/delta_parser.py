import json
from typing import Optional


class DeltaParser:
    @staticmethod
    def to_plain_text(value: Optional[str]) -> str:
        if not value:
            return ""

        try:
            data = json.loads(value)
        except json.JSONDecodeError:
            return str(value)

        if not isinstance(data, dict):
            return str(value)

        ops = data.get("ops")
        if not isinstance(ops, list):
            return str(value)

        parts = []
        for op in ops:
            insert = op.get("insert")
            if isinstance(insert, str):
                parts.append(insert)

        return "".join(parts).strip()
