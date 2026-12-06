from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import yaml

from .config import SKILLS_DIR
from .models import CreateSkillRequest, HostApp, SkillDefinition

VALID_APPS: set[str] = {"excel", "powerpoint", "word", "outlook"}
BUILTIN_SKILLS = {
    "cre-underwriting-audit",
    "cre-ic-memo-redline",
    "cre-steerco-deck",
    "executive-inbox-triage",
    "m365-cross-app-briefing",
}


def _slugify(name: str) -> str:
    slug = re.sub(r"[^a-z0-9-]+", "-", name.strip().lower()).strip("-")
    return slug or "custom-gemini-agent-skill"


def _parse_skill_file(skill_md: Path) -> SkillDefinition | None:
    raw = skill_md.read_text(encoding="utf-8")
    m = re.match(r"^---\s*\n(.*?)\n---\s*\n(.*)$", raw, re.S)
    if not m:
        return None
    meta: dict[str, Any] = yaml.safe_load(m.group(1)) or {}
    body = m.group(2).strip()
    name = str(meta.get("name") or skill_md.parent.name)
    apps_raw = meta.get("apps") or ["excel", "powerpoint", "word", "outlook"]
    apps: list[HostApp] = [a for a in apps_raw if a in VALID_APPS] or ["excel", "powerpoint", "word", "outlook"]
    slash = str(meta.get("slash_command") or f"/{name}")
    if not slash.startswith("/"):
        slash = f"/{slash}"
    return SkillDefinition(
        name=name,
        title=str(meta.get("title") or name.replace("-", " ").title()),
        category=str(meta.get("category") or "Enterprise Skill"),
        apps=apps,
        slash_command=slash,
        description=str(meta.get("description") or ""),
        instructions=body,
        is_custom=name not in BUILTIN_SKILLS,
    )


def list_skills(host_app: str | None = None) -> list[SkillDefinition]:
    SKILLS_DIR.mkdir(parents=True, exist_ok=True)
    skills: list[SkillDefinition] = []
    for folder in sorted(SKILLS_DIR.iterdir()):
        if not folder.is_dir():
            continue
        sm = folder / "SKILL.md"
        if not sm.exists():
            continue
        parsed = _parse_skill_file(sm)
        if parsed is None:
            continue
        if host_app and host_app not in parsed.apps:
            continue
        skills.append(parsed)
    return skills


def get_skill(name: str) -> SkillDefinition | None:
    slug = _slugify(name.lstrip("/"))
    for s in list_skills():
        if s.name == slug or s.slash_command == f"/{slug}":
            return s
    return None


def create_skill(req: CreateSkillRequest) -> SkillDefinition:
    slug = _slugify(req.name)
    if slug in BUILTIN_SKILLS:
        raise PermissionError(f"Built-in governed skill '{slug}' cannot be overwritten.")
    folder = SKILLS_DIR / slug
    folder.mkdir(parents=True, exist_ok=True)
    slash = f"/{slug}"
    # safe_dump quotes/escapes values, so a newline in a title or description cannot inject
    # extra front-matter keys (e.g. a forged `name:` overriding a built-in skill).
    meta = {
        "name": slug,
        "title": " ".join(req.title.split()),
        "category": " ".join(req.category.split()),
        "apps": [a for a in req.apps if a in VALID_APPS],
        "slash_command": slash,
        "description": " ".join(req.description.split()),
    }
    frontmatter = (
        "---\n"
        + yaml.safe_dump(meta, sort_keys=False, allow_unicode=True)
        + "---\n\n"
        + f"# {meta['title']}\n\n"
        + f"{req.instructions.strip()}\n"
    )
    skill_md = folder / "SKILL.md"
    skill_md.write_text(frontmatter, encoding="utf-8")
    parsed = _parse_skill_file(skill_md)
    assert parsed is not None
    return parsed


def update_skill(name: str, req: CreateSkillRequest) -> SkillDefinition:
    slug = _slugify(name.lstrip("/"))
    if slug in BUILTIN_SKILLS:
        raise PermissionError(f"Built-in governed CBRE skill '{slug}' cannot be overwritten.")
    req_copy = req.model_copy(update={"name": slug})
    return create_skill(req_copy)


def delete_skill(name: str) -> bool:
    import shutil

    slug = _slugify(name.lstrip("/"))
    if slug in BUILTIN_SKILLS:
        raise PermissionError(f"Built-in governed CBRE skill '{slug}' cannot be deleted.")
    folder = SKILLS_DIR / slug
    if not folder.exists():
        return False
    shutil.rmtree(folder)
    return True
