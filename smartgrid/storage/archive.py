from __future__ import annotations

import copy
from pathlib import Path
import uuid

from smartgrid.core.models import LayoutTemplate
from .repository import VERSION, atomic_json, read_json, durable_template


def export_archive(path, templates) -> None:
    """Only named layouts: per-space profiles are keyed by this PC's monitors
    and virtual desktops, useless elsewhere, and rebuild themselves."""
    atomic_json(Path(path), {
        "format": "smartgrid-layouts",
        "version": VERSION,
        "templates": [durable_template(t) for t in templates],
    })


def replace_archive(path, existing_templates) -> dict:
    """The archive's layouts, to replace the whole list with the same ids and
    order, and what replacing it would delete or change. Profiles and variants
    of older archives are ignored. Raises ValueError, nothing being changed,
    for a file without layouts, two layouts of the same name or an invalid one."""
    data = read_json(Path(path))
    if data.get("format") != "smartgrid-layouts":
        raise ValueError("This is not a supported SmartGrid layout archive.")
    raw = data.get("templates")
    if not isinstance(raw, list):
        raise ValueError("The archive contains invalid layouts.")
    if not raw:
        raise ValueError("The archive contains no layout.")
    templates, names, ids = [], set(), set()
    for value in raw:
        try:
            template = LayoutTemplate.from_dict(value)
        except Exception as exc:
            raise ValueError(f"The archive contains an invalid layout: {exc}") from None
        if not isinstance(template.name, str) or not template.name.strip() or not isinstance(template.id, str) or not template.id:
            raise ValueError("The archive contains a layout without a name or id.")
        if template.name.casefold() in names:
            raise ValueError(f"The archive contains two layouts named \"{template.name}\".")
        if template.id in ids:
            template.id = uuid.uuid4().hex
        names.add(template.name.casefold())
        ids.add(template.id)
        for assignment in template.assignments:
            if assignment:
                assignment.window_id = None
        templates.append(template)
    incoming = {t.id: durable_template(t) for t in templates}
    deleted = [t.name for t in existing_templates if t.id not in incoming]
    changed = [t.name for t in existing_templates
               if t.id in incoming and durable_template(t) != incoming[t.id]]
    identical = [durable_template(t) for t in existing_templates] == list(incoming.values())
    return {"templates": templates, "deleted": deleted, "changed": changed, "identical": identical}
