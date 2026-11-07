"""Run generate off the UI process. Preview is not part of this job."""

from __future__ import annotations

import json
import sys
import traceback
from pathlib import Path


def _write(path: Path, payload: dict) -> None:
    path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")


def _status(path: Path, message: str) -> None:
    path.write_text(message, encoding="utf-8")


def main() -> int:
    if len(sys.argv) < 6:
        print("usage: job_worker.py excel template output mappings result.json [status.txt]", file=sys.stderr)
        return 2
    excel, template, output, mappings, result = (Path(arg) for arg in sys.argv[1:6])
    status_path = Path(sys.argv[6]) if len(sys.argv) > 6 else result.with_name("status.txt")
    try:
        from filler import FillError, generate
    except Exception as exc:
        _write(result, {"ok": False, "title": "Unexpected error", "error": str(exc)})
        return 1

    def progress(message: str) -> None:
        _status(status_path, message)

    try:
        replacements, hits = generate(excel, template, output, mappings, progress=progress)
    except FillError as exc:
        _write(result, {"ok": False, "title": "Could not fill document", "error": str(exc)})
        return 1
    except Exception as exc:
        _write(
            result,
            {
                "ok": False,
                "title": "Unexpected error",
                "error": str(exc),
                "trace": traceback.format_exc(),
            },
        )
        return 1

    progress("Saved")
    _write(
        result,
        {
            "ok": True,
            "replacements": replacements,
            "hits": hits,
            "output": str(output),
        },
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
