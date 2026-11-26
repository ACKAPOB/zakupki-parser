from __future__ import annotations

FINAL_STAGE_MARKERS = (
    "завершена",
    "отменена",
    "контракт заключен",
    "исполнение завершено",
    "не состоялась",
)


def is_final_stage(stage: str | None) -> bool:
    """Закупка в финальном статусе — дальше её обновлять нет смысла."""
    if not stage:
        return False
    s = stage.strip().lower()
    return any(marker in s for marker in FINAL_STAGE_MARKERS)
