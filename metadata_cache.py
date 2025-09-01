import os
import json
import uuid
from datetime import datetime, date, time
from typing import Any, Dict, Optional, List


def _to_jsonable(obj: Any) -> Any:
    """
    Recursively convert arbitrary Python objects into JSON-serializable types.
    Handles: datetime/date/time, pandas.Timestamp, numpy types, Decimal, sets/tuples, Path,
    and falls back to str() for unknown objects.
    """
    if obj is None or isinstance(obj, (str, int, float, bool)):
        return obj

    if isinstance(obj, (datetime, date, time)):
        return obj.isoformat()

    try:
        import pandas as pd  # type: ignore
        if isinstance(obj, pd.Timestamp):
            return obj.to_pydatetime().isoformat()
    except Exception:
        pass

    try:
        import numpy as np  # type: ignore
        if isinstance(obj, np.generic):
            return obj.item()
        if isinstance(obj, np.ndarray):
            return [_to_jsonable(x) for x in obj.tolist()]
    except Exception:
        pass

    try:
        from decimal import Decimal  # type: ignore
        if isinstance(obj, Decimal):
            return float(obj)
    except Exception:
        pass

    try:
        from pathlib import Path  # type: ignore
        if isinstance(obj, Path):
            return str(obj)
    except Exception:
        pass

    if isinstance(obj, dict):
        return {str(_to_jsonable(k)): _to_jsonable(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple, set)):
        return [_to_jsonable(x) for x in obj]

    return str(obj)


class MetadataCache:
    """
    Very simple file-based cache for source/template/mapping objects.

    save(kind, payload, **meta) -> cache_id
    load(cache_id) -> { "id":..., "kind":..., "created_at":..., "payload":..., **meta }
    """

    def __init__(self, root: str = "cache"):
        self.root = root
        os.makedirs(self.root, exist_ok=True)

    def _path_for_id(self, cache_id: str) -> str:
        return os.path.join(self.root, f"{cache_id}.json")

    def save(self, kind: str, payload: Any, **meta) -> str:
        """
        Persist a payload under a generated id.
        kind: "source" | "template" | "mapping" | ...
        meta: any extra metadata, e.g. source_path
        """
        ts = datetime.utcnow().strftime("%Y%m%dT%H%M%S")
        rnd = uuid.uuid4().hex[:8]
        cache_id = f"{kind}_{ts}_{rnd}"
        record: Dict[str, Any] = {
            "id": cache_id,
            "kind": kind,
            "created_at": datetime.utcnow().isoformat() + "Z",
            "payload": payload,
        }
        if meta:
            record.update(meta)

        path = self._path_for_id(cache_id)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(_to_jsonable(record), f, ensure_ascii=False, indent=2)
        return cache_id

    def load(self, cache_id: str) -> Dict[str, Any]:
        """
        Load a cache record by id. Raises FileNotFoundError if missing.
        """
        path = self._path_for_id(cache_id)
        if not os.path.exists(path):
            raise FileNotFoundError(f"Cache id not found: {cache_id}")
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)

    def delete(self, cache_id: str) -> bool:
        """
        Delete a cache record by id. Returns True if deleted.
        """
        path = self._path_for_id(cache_id)
        if os.path.exists(path):
            os.remove(path)
            return True
        return False

    def clear(self, kind: Optional[str] = None) -> int:
        """
        Clear all cache records, or only those of a given kind.
        Returns count of deleted files.
        """
        count = 0
        for name in os.listdir(self.root):
            if not name.endswith(".json"):
                continue
            if kind and not name.startswith(f"{kind}_"):
                continue
            try:
                os.remove(os.path.join(self.root, name))
                count += 1
            except Exception:
                pass
        return count