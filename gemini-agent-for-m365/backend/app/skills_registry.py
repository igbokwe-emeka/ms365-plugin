from __future__ import annotations

import re
import shutil
from pathlib import Path
from typing import Any

import yaml

from .config import SKILLS_DIR
from .db import delete_user_skill, list_user_skills, upsert_user_skill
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
        scope="org",
        owner_user_id="",
    )


def list_skills(host_app: str | None = None, user_id: str | None = None) -> list[SkillDefinition]:
    SKILLS_DIR.mkdir(parents=True, exist_ok=True)
    skills_by_name: dict[str, SkillDefinition] = {}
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
        skills_by_name[parsed.name] = parsed

    if user_id:
        for row in list_user_skills(user_id):
            slug = str(row["slug"])
            if slug in BUILTIN_SKILLS:
                continue
            apps: list[HostApp] = [a for a in row["apps"] if a in VALID_APPS] or ["excel", "powerpoint", "word", "outlook"]
            if host_app and host_app not in apps:
                continue
            skills_by_name[slug] = SkillDefinition(
                name=slug,
                title=row["title"],
                category=row["category"],
                apps=apps,
                slash_command=f"/{slug}",
                description=row["description"],
                instructions=row["instructions"],
                is_custom=True,
                scope="personal",
                owner_user_id=user_id,
            )

    return list(skills_by_name.values())


def get_skill(name: str, user_id: str | None = None) -> SkillDefinition | None:
    slug = _slugify(name.lstrip("/"))
    for s in list_skills(user_id=user_id):
        if s.name == slug or s.slash_command == f"/{slug}":
            return s
    return None


def create_skill(req: CreateSkillRequest, owner_user_id: str = "") -> SkillDefinition:
    slug = _slugify(req.name)
    if slug in BUILTIN_SKILLS:
        raise PermissionError(f"Built-in governed skill '{slug}' cannot be overwritten.")

    clean_title = " ".join(req.title.split())
    clean_cat = " ".join(req.category.split())
    clean_apps: list[HostApp] = [a for a in req.apps if a in VALID_APPS] or ["excel", "powerpoint", "word", "outlook"]
    clean_desc = " ".join(req.description.split())

    if req.scope == "personal":
        if not owner_user_id:
            raise PermissionError("Owner user identity required for personal skill.")
        saved = upsert_user_skill(
            owner_user_id=owner_user_id,
            slug=slug,
            title=clean_title,
            category=clean_cat,
            apps=list(clean_apps),
            description=clean_desc,
            instructions=req.instructions.strip(),
        )
        return SkillDefinition(
            name=slug,
            title=saved["title"],
            category=saved["category"],
            apps=clean_apps,
            slash_command=f"/{slug}",
            description=saved["description"],
            instructions=saved["instructions"],
            is_custom=True,
            scope="personal",
            owner_user_id=owner_user_id,
        )

    folder = SKILLS_DIR / slug
    folder.mkdir(parents=True, exist_ok=True)
    slash = f"/{slug}"
    meta = {
        "name": slug,
        "title": clean_title,
        "category": clean_cat,
        "apps": list(clean_apps),
        "slash_command": slash,
        "description": clean_desc,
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


def update_skill(name: str, req: CreateSkillRequest, owner_user_id: str = "", is_admin: bool = True) -> SkillDefinition:
    slug = _slugify(name.lstrip("/"))
    if slug in BUILTIN_SKILLS:
        raise PermissionError(f"Built-in governed CBRE skill '{slug}' cannot be overwritten.")
    if not is_admin:
        # Standard users can only update their own personal skills
        req_copy = req.model_copy(update={"name": slug, "scope": "personal"})
        return create_skill(req_copy, owner_user_id=owner_user_id)
    req_copy = req.model_copy(update={"name": slug})
    return create_skill(req_copy, owner_user_id=owner_user_id)


def delete_skill(name: str, owner_user_id: str = "", is_admin: bool = True) -> bool:
    slug = _slugify(name.lstrip("/"))
    if slug in BUILTIN_SKILLS:
        raise PermissionError(f"Built-in governed CBRE skill '{slug}' cannot be deleted.")
    if owner_user_id and delete_user_skill(owner_user_id, slug):
        return True
    if not is_admin:
        raise PermissionError("Standard users can only delete their own personal skills.")
    folder = SKILLS_DIR / slug
    if not folder.exists():
        return False
    shutil.rmtree(folder)
    return True
