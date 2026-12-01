"""Student details available from the Moodle submission folder."""

import re


def student_details(folder: str) -> tuple[str, str, str]:
    """Read Moodle's name and numeric folder identifier, preserving leading zeroes."""
    name_first = re.fullmatch(r"(.+?)_(\d+)(?:_.*)?", folder)
    id_first = re.fullmatch(r"(\d+)\s+-\s+(.+?)(?:\s+-\s+.*)?", folder)
    if name_first:
        name, identifier = name_first.groups()
    elif id_first:
        identifier, name = id_first.groups()
    else:
        anonymous = re.fullmatch(r"(\d+)(?:_assignsubmission(?:_.*)?)?", folder, re.IGNORECASE)
        return "", "", anonymous.group(1) if anonymous else ""

    name = name.strip()
    if not name or re.fullmatch(r"Participant(?:\s+\d+)?", name, re.IGNORECASE):
        return "", "", identifier
    # Moodle folders in this workflow use surname first. A comma gives an explicit
    # boundary for compound surnames such as "de Vries, Anne Marie".
    if "," in name:
        last, first = name.split(",", 1)
    else:
        parts = name.split(maxsplit=1)
        last, first = parts[0], parts[1] if len(parts) > 1 else ""
    return first.strip(), last.strip(), identifier


def student_label(folder: str, show_names: bool, show_numbers: bool) -> str:
    first, last, identifier = student_details(folder)
    parts = []
    if show_names and (first or last):
        parts.append(f"{first} {last}".strip())
    if show_numbers and identifier:
        parts.append(f"ID {identifier}")
    return " · ".join(parts)
