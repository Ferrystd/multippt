"""The single show file is the only application configuration source."""

from pathlib import Path

from tools.validate_config import (
    DataError, ToolError, file_errors, load_validator, load_yaml,
    normalize_show, resolve_show_path, show_errors, structure_errors,
)


def load_show(path, check_files=None):
    path = Path(path).resolve()
    show = load_yaml(path)
    errors = structure_errors(load_validator("multippt-show.schema.yaml"), show, path)
    if not errors:
        errors = show_errors(show)
    if errors:
        raise DataError("\n".join(errors))
    show = normalize_show(show)
    if check_files is None:
        check_files = show["runtime"]["mode"] != "simulate"
    if check_files:
        errors = file_errors(show, path)
        if errors:
            raise DataError("\n".join(errors))
    return show


def resolve_decks(show, path):
    return {channel: resolve_show_path(path, definition["deck"])
            for channel, definition in show["channels"].items()}


def resolve_runtime_paths(show, path):
    runtime = show.get("runtime", {})
    return {field: resolve_show_path(path, runtime[field]) if field in runtime else None
            for field in ("script", "log")}
