"""Offline YAML-only configuration validation; never controls a presentation."""

import argparse
import copy
import math
import ntpath
import re
import sys
from pathlib import Path, PureWindowsPath


SCHEMA_DIR = Path(__file__).resolve().parents[1] / "schemas"
# Future execution contract only: this validator never executes event chains.
MAX_ACTIONS_PER_CHAIN = 64
YAML_TAG_PREFIX = "tag:yaml.org,2002:"
ALLOWED_TAGS = {YAML_TAG_PREFIX + name for name in
                ("map", "seq", "str", "null", "bool", "int", "float")}


class DataError(Exception):
    pass


class ToolError(Exception):
    pass


def pointer(parts):
    return "/" + "/".join(str(part).replace("~", "~0").replace("/", "~1")
                           for part in parts)


def location(path, mark):
    return "{}:{}:{}".format(path, mark.line + 1, mark.column + 1)


def new_yaml():
    try:
        from ruamel.yaml import YAML
    except ImportError as exc:
        raise ToolError("Missing dependency ruamel.yaml; install requirements-dev.txt") from exc
    parser = YAML(typ="safe", pure=True)
    parser.version = (1, 2)
    parser.allow_duplicate_keys = False
    return parser


def check_yaml_node(node, path):
    if node is None:
        return
    if node.tag not in ALLOWED_TAGS:
        raise DataError("{}: unsupported YAML tag {}".format(
            location(path, node.start_mark), node.tag))
    if node.id == "mapping":
        for key, value in node.value:
            if key.value == "<<":
                raise DataError("{}: merge keys are not supported".format(
                    location(path, key.start_mark)))
            if key.tag != YAML_TAG_PREFIX + "str":
                raise DataError("{}: mapping keys must be strings".format(
                    location(path, key.start_mark)))
            check_yaml_node(value, path)
    elif node.id == "sequence":
        for item in node.value:
            check_yaml_node(item, path)


def check_plain_values(value, path, parts=()):
    if type(value) is dict:
        for key, item in value.items():
            if type(key) is not str:
                raise DataError("{}{}: mapping keys must be strings".format(path, pointer(parts)))
            check_plain_values(item, path, parts + (key,))
    elif type(value) is list:
        for index, item in enumerate(value):
            check_plain_values(item, path, parts + (index,))
    elif type(value) is float:
        if not math.isfinite(value):
            raise DataError("{}{}: NaN/Infinity are not supported".format(path, pointer(parts)))
    elif value is not None and type(value) not in (str, bool, int):
        raise DataError("{}{}: unsupported scalar type {}".format(
            path, pointer(parts), type(value).__name__))


def load_yaml(path):
    path = Path(path)
    if path.suffix.lower() not in (".yaml", ".yml"):
        raise DataError("{}: only .yaml/.yml configuration files are accepted".format(path))
    try:
        content = path.read_text(encoding="utf-8-sig")
    except (OSError, UnicodeError, ValueError) as exc:
        raise DataError("{}: cannot read YAML: {}".format(path, exc)) from exc
    parser = new_yaml()
    from ruamel.yaml.error import YAMLError
    from ruamel.yaml.tokens import AliasToken, AnchorToken, DirectiveToken, TagToken
    try:
        for token in parser.scan(content):
            if isinstance(token, (AliasToken, AnchorToken)):
                raise DataError("{}: anchors and aliases are not supported".format(
                    location(path, token.start_mark)))
            if isinstance(token, DirectiveToken):
                if token.name != "YAML" or token.value != (1, 2):
                    raise DataError("{}: only the YAML 1.2 directive is supported".format(
                        location(path, token.start_mark)))
            if isinstance(token, TagToken):
                handle, suffix = token.value
                tag = YAML_TAG_PREFIX + suffix if handle == "!!" else ""
                if tag not in ALLOWED_TAGS:
                    raise DataError("{}: custom/unsupported YAML tags are not supported".format(
                        location(path, token.start_mark)))
        # Inspect nodes before construction so merge keys and non-string keys
        # cannot disappear through YAML's normal construction behavior.
        check_yaml_node(new_yaml().compose(content), path)
        value = new_yaml().load(content)
        check_plain_values(value, path)
        return value
    except YAMLError as exc:
        raise DataError("{}: invalid YAML: {}".format(path, exc)) from exc
    except (ValueError, TypeError, OverflowError, LookupError) as exc:
        # Built-in explicit tags can reach scalar constructors (e.g. !!int abc)
        # that raise ordinary Python exceptions instead of marked YAML errors.
        raise DataError("{}: invalid YAML scalar: {}".format(path, exc)) from exc


def check_local_schema_refs(value):
    if isinstance(value, dict):
        for key, item in value.items():
            if key in ("$ref", "$dynamicRef", "$recursiveRef"):
                if not isinstance(item, str) or not item.startswith("#"):
                    raise ToolError("Schema references must be within the same file: {!r}".format(item))
            check_local_schema_refs(item)
    elif isinstance(value, list):
        for item in value:
            check_local_schema_refs(item)


def load_validator(filename):
    try:
        from jsonschema import Draft202012Validator
    except ImportError as exc:
        raise ToolError("Missing dependency jsonschema; install requirements-dev.txt") from exc
    try:
        schema = load_yaml(SCHEMA_DIR / filename)
        check_local_schema_refs(schema)
        Draft202012Validator.check_schema(schema)
        return Draft202012Validator(schema)
    except DataError as exc:
        raise ToolError("Invalid local schema: {}".format(exc)) from exc
    except ToolError:
        raise
    except Exception as exc:
        raise ToolError("Invalid local schema {}: {}".format(filename, exc)) from exc


def structure_errors(validator, value, path):
    try:
        return ["{}{}: {}".format(path, pointer(error.absolute_path), error.message)
                for error in validator.iter_errors(value)]
    except Exception as exc:
        raise ToolError("Cannot evaluate local schema: {}".format(exc)) from exc


def local_path_error(value):
    if not isinstance(value, str) or not value:
        return "path must be a non-empty string"
    drive = ntpath.splitdrive(value)[0]
    is_drive_letter = re.fullmatch(r"[A-Za-z]:", drive) is not None
    is_uri = re.match(r"^[A-Za-z][A-Za-z0-9+.-]*:", value) and not is_drive_letter
    is_absolute = bool(drive) and ntpath.isabs(value) and (
        is_drive_letter or drive.startswith(("\\\\", "//")))
    is_relative = not drive and not value.startswith(("\\", "/"))
    if "\x00" in value or is_uri or not (is_absolute or is_relative):
        return ("path must be a relative path or full Windows absolute path; "
                "URI, NUL and drive-relative/root-only paths are not supported")
    return None


def resolve_show_path(show_path, value):
    """Resolve a validated local path relative to the YAML file, never cwd."""
    error = local_path_error(value)
    if error:
        raise DataError(error)
    base = Path(show_path).resolve().parent
    target = Path(value) if ntpath.isabs(value) else base.joinpath(*PureWindowsPath(value).parts)
    return target.resolve()


def show_errors(show):
    errors = []
    channels = show["channels"]
    for field in ("script", "log"):
        value = show.get("runtime", {}).get(field)
        if value is not None:
            error = local_path_error(value)
            if error:
                errors.append("{}: {}".format(pointer(("runtime", field)), error))
    for channel_id, channel in channels.items():
        base = ("channels", channel_id)
        error = local_path_error(channel["deck"])
        if error:
            errors.append("{}: {}".format(pointer(base + ("deck",)), error))
        slide_ids = set()
        for alias, slide in channel["slides"].items():
            if slide["slideId"] in slide_ids:
                errors.append("{}: duplicate slideId within channel".format(
                    pointer(base + ("slides", alias, "slideId"))))
            slide_ids.add(slide["slideId"])
            shape_ids = set()
            for shape_alias, shape in slide.get("shapes", {}).items():
                if shape["shapeId"] in shape_ids:
                    errors.append("{}: duplicate shapeId within slide".format(
                        pointer(base + ("slides", alias, "shapes", shape_alias, "shapeId"))))
                shape_ids.add(shape["shapeId"])

    def check_reference(reference, parts):
        channel = channels.get(reference["channel"])
        if channel is None:
            errors.append("{}: unknown channel {!r}".format(
                pointer(parts + ("channel",)), reference["channel"]))
            return
        slide = channel["slides"].get(reference["slide"])
        if slide is None:
            errors.append("{}: unknown slide alias {!r}".format(
                pointer(parts + ("slide",)), reference["slide"]))
            return
        if "shape" in reference and reference["shape"] not in slide.get("shapes", {}):
            errors.append("{}: unknown shape alias {!r}".format(
                pointer(parts + ("shape",)), reference["shape"]))

    for index, rule in enumerate(show["rules"]):
        base = ("rules", index)
        check_reference(rule["when"], base + ("when",))
        for field in ("conditions", "actions"):
            for item_index, item in enumerate(rule.get(field, [])):
                check_reference(item, base + (field, item_index))
    return errors


def normalize_show(show):
    """Copy a structurally and semantically valid show, filling omitted defaults."""
    normalized = copy.deepcopy(show)
    normalized.setdefault("engine", "powerpoint")
    normalized.setdefault("runtime", {}).setdefault("mode", "normal")
    for channel in normalized["channels"].values():
        channel.setdefault("engine", normalized["engine"])
    for rule in normalized["rules"]:
        rule.setdefault("enabled", True)
        rule.setdefault("priority", 0)
        rule.setdefault("acceptLinkedEvents", False)
        rule.setdefault("conditions", [])
        for action in rule["actions"]:
            if action["type"] == "gotoSlide":
                action.setdefault("resetAnimations", True)
    return normalized


def file_errors(show, show_path):
    errors = []
    for channel_id, channel in show["channels"].items():
        filename = channel["deck"]
        try:
            target = resolve_show_path(show_path, filename)
            if not target.is_file():
                errors.append("channel {!r}: deck file does not exist: {}".format(channel_id, target))
        except (DataError, OSError, ValueError) as exc:
            errors.append("channel {!r}: invalid deck path: {}".format(channel_id, exc))
    return errors


def main(argv=None):
    parser = argparse.ArgumentParser(description="Validate MultiPPT YAML configuration offline; no playback.")
    parser.add_argument("show", type=Path, help="show .yaml/.yml file")
    args = parser.parse_args(argv)
    try:
        # Always load the bundled show schema, never a schema named by input.
        show_validator = load_validator("multippt-show.schema.yaml")
        show = load_yaml(args.show)
        errors = structure_errors(show_validator, show, args.show)
        if not errors:
            errors.extend("{}{}".format(args.show, error) for error in show_errors(show))
        if not errors:
            show = normalize_show(show)
            if show["runtime"]["mode"] != "simulate":
                errors.extend(file_errors(show, args.show))
        if errors:
            for error in errors:
                print("ERROR: " + error, file=sys.stderr)
            return 1
    except DataError as exc:
        print("ERROR: {}".format(exc), file=sys.stderr)
        return 1
    except ToolError as exc:
        print("TOOL ERROR: {}".format(exc), file=sys.stderr)
        return 2
    print("OK: YAML structure and references validated.")
    if show["runtime"]["mode"] != "simulate":
        print("Deck file existence checked only; PPTX contents were not inspected.")
    print("resource-not-verified: real slide/shape IDs, screens and software capabilities were not verified.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
