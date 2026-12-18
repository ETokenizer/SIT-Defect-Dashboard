"""
Defect Quality Check - rule engine (Category 1-10)
Ported from SIT2 Defect Quality Check V3.6 (defect_rules.evaluate) for the
CALM Defect Status Dashboard. Same rule codes, messages and severities.

Differences, agreed for the dashboard:
- Only OPEN defects are checked (closed defects return no findings).
- Per-view exceptions from quality_rules.json -> views (skip / severity).
- Scope view: DM = Data Migration, SIT2, BLANK = Scope blank.
Severity: E = Error, W = Warning, I = Info (hint only, not non-compliant)
"""
import re
from datetime import date, datetime

RULES = {
    "R2_SCOPE_BLANK":   ("2. Scope",          "Scope is empty"),
    "R2_SCOPE_INVALID": ("2. Scope",          "Scope is not a valid workstream"),
    "R2_SCOPE_MOCK":    ("2. Scope",          "MOCK issue: Scope should be MOCK2"),
    "R3_PRIO_BLANK":    ("3. Priority",       "Priority is empty"),
    "R4_REL_BLANK":     ("4. Release",        "Release is empty (must be SIT2)"),
    "R4_REL_NOT_SIT2":  ("4. Release",        "Release must be SIT2 for new defects"),
    "R5_TEAM_BLANK":    ("5. Team",           "Team is empty"),
    "R5_TEAM_SEC":      ("5. Team",           "Authorization issue: Team must be PHASE2_RTR - Security & Controls"),
    "R5_TEAM_DATA":     ("5. Team",           "Data issue: Team should be PHASE2_Data - Data Conversion"),
    "R6_RESP_BLANK":    ("6. Responsible",    "Responsible is not assigned"),
    "R8_TAG_BLANK":     ("8. Tags",           "Tags empty"),
    "R8_TAG_FORMAT":    ("8. Tags",           "Tag format must be 'WS: Sub-workstream'"),
    "R9_CLASS_PRECLOSE":("9. Classification", "Classification / Sub-classification must be filled before closing"),
    "R9_CLASS_OPEN":    ("9. Classification", "Classification not yet filled (required before close)"),
    "R9_SUBCLASS":      ("9. Classification", "Sub-classification is empty"),
    "R10_OVERDUE":      ("10. Planning",      "Planned completion date has passed"),
    "R10_NO_PLAN":      ("10. Planning",      "No planned completion date"),
    "R10_STALE":        ("10. Planning",      "No update in CALM recently"),
}
RULE_FIELD = {
    "R2_SCOPE_BLANK": "scope", "R2_SCOPE_INVALID": "scope", "R2_SCOPE_MOCK": "scope",
    "R3_PRIO_BLANK": "priority", "R4_REL_BLANK": "release", "R4_REL_NOT_SIT2": "release",
    "R5_TEAM_BLANK": "team", "R5_TEAM_SEC": "team", "R5_TEAM_DATA": "team",
    "R6_RESP_BLANK": "responsible", "R8_TAG_BLANK": "tags", "R8_TAG_FORMAT": "tags",
    "R9_CLASS_PRECLOSE": "classification", "R9_CLASS_OPEN": "classification", "R9_SUBCLASS": "classification",
    "R10_OVERDUE": "planned", "R10_NO_PLAN": "planned", "R10_STALE": "changed",
}
# Default severity per rule as in V3.6 (variable ones noted) - used for the reference table
RULE_SEV = {
    "R2_SCOPE_BLANK": "E", "R2_SCOPE_INVALID": "E", "R2_SCOPE_MOCK": "E", "R3_PRIO_BLANK": "E",
    "R4_REL_BLANK": "E", "R4_REL_NOT_SIT2": "W", "R5_TEAM_BLANK": "E", "R5_TEAM_SEC": "E", "R5_TEAM_DATA": "W",
    "R6_RESP_BLANK": "W/E", "R8_TAG_BLANK": "W", "R8_TAG_FORMAT": "E", "R9_CLASS_PRECLOSE": "W",
    "R9_CLASS_OPEN": "I", "R9_SUBCLASS": "I", "R10_OVERDUE": "W", "R10_NO_PLAN": "I", "R10_STALE": "I",
}

_TAG_SPLIT = re.compile(r"(?:^|\s+)\d+\.\s+")
_TAG_FORMAT = re.compile(r"^[A-Za-z&\-]+(?:\s*[A-Za-z&\-]+)?\s*:\s*\S")


def _s(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.isoformat()
    return str(v).replace("\u00a0", " ").strip()


def split_tags(text):
    text = _s(text)
    if not text:
        return []
    parts = []
    for line in re.split(r"[\r\n]+", text):
        for p in _TAG_SPLIT.split(line):
            p = p.strip()
            if p:
                parts.append(p)
    return parts


def _contains_any(text, markers):
    t = (text or "").lower()
    return any(m.lower() in t for m in markers if m)


def evaluate(f, qcfg, view, today=None):
    """f: dict with title, scope, status, priority, release, team, responsible, tags_raw, workstream_raw,
    classification, subclass, created (date), changed (date), planned (date), is_open."""
    if not f["is_open"]:
        return None
    today = today or date.today()
    vrules = (qcfg.get("views") or {}).get(view, {})
    skip = set(vrules.get("skip", []))
    sev_override = vrules.get("severity", {})
    title, scope, team = f["title"], f["scope"], f["team"]
    status = f["status"]
    created, changed, planned = f["created"], f["changed"], f["planned"]
    age = (today - created).days if created else None
    is_sec = (_contains_any(team, qcfg["security_markers_in_team"])
              or _contains_any(f["subclass"], qcfg["security_markers_in_subclass"])
              or scope.replace(" ", "").lower() == "security&controls")
    is_mock = _contains_any(title, qcfg["mock_title_markers"])
    is_data = (scope.upper() in ("DATA", qcfg["mock_scope"].upper())
               or _contains_any(f["workstream_raw"], qcfg["data_markers_in_workstream"]))
    pre_close = status.lower() in {s.lower() for s in qcfg["pre_close_statuses"]}
    issues = []

    def add(code, sev, detail=""):
        if code in skip:
            return
        sev = sev_override.get(code, sev)
        rule, msg = RULES[code]
        issues.append({"code": code, "sev": sev, "field": RULE_FIELD[code], "rule": rule,
                       "msg": msg + (f" ({detail})" if detail else "")})

    # 1 Title: retired in V3.6 (no finding)
    valid = {v.lower() for v in qcfg["valid_scopes"]}
    if not scope:
        add("R2_SCOPE_BLANK", "E")
    elif scope.lower() not in valid:
        add("R2_SCOPE_INVALID", "E", f"'{scope}'")
    if is_mock and scope.upper() != qcfg["mock_scope"].upper():
        add("R2_SCOPE_MOCK", "E", f"current '{scope or '-'}'")
    if not f["priority"]:
        add("R3_PRIO_BLANK", "E")
    cutoff = None
    try:
        cutoff = datetime.strptime(qcfg.get("release_check_created_from", ""), "%Y-%m-%d").date()
    except ValueError:
        pass
    exempt = {s.upper() for s in qcfg.get("release_exempt_scopes", [])}
    if scope.upper() not in exempt and created is not None and (cutoff is None or created >= cutoff):
        if not f["release"]:
            add("R4_REL_BLANK", "E")
        elif f["release"].upper() != qcfg["target_release"].upper():
            add("R4_REL_NOT_SIT2", "W", f"current '{f['release']}', created {created.isoformat()}")
    if not team:
        add("R5_TEAM_BLANK", "E")
    elif is_sec and team.lower() != qcfg["security_team"].lower():
        add("R5_TEAM_SEC", "E", f"current '{team}'")
    elif is_data and not is_sec and not team.lower().startswith(qcfg["data_team_prefix"].lower()):
        add("R5_TEAM_DATA", "W", f"current '{team}'")
    if not f["responsible"]:
        late = age is not None and age > int(qcfg["unassigned_error_after_days"])
        add("R6_RESP_BLANK", "E" if late else "W", f"open {age} days" if age is not None else "")
    tags = split_tags(f["tags_raw"])
    if not tags:
        add("R8_TAG_BLANK", "W")
    else:
        bad = [t for t in tags if not _TAG_FORMAT.match(t)]
        if bad:
            add("R8_TAG_FORMAT", "E", "current '" + "', '".join(bad) + "'")
    if not f["classification"] or not f["subclass"]:
        if pre_close:
            add("R9_CLASS_PRECLOSE", "W")
        elif not f["classification"]:
            add("R9_CLASS_OPEN", "I")
        else:
            add("R9_SUBCLASS", "I")
    if planned and planned < today:
        add("R10_OVERDUE", "W", f"{(today - planned).days} days, planned {planned.isoformat()}")
    elif not planned:
        add("R10_NO_PLAN", "I")
    if changed and (today - changed).days > int(qcfg["stale_after_days"]):
        add("R10_STALE", "I", f"last change {(today - changed).days} days ago")
    n_e = sum(1 for i in issues if i["sev"] == "E")
    n_w = sum(1 for i in issues if i["sev"] == "W")
    return {"issues": issues, "n_error": n_e, "n_warn": n_w,
            "compliance": "Error" if n_e else ("Warning" if n_w else "OK")}


def reference(qcfg):
    """Rule x view applicability table for the UI."""
    out = []
    for code, (rule, msg) in RULES.items():
        row = {"code": code, "rule": rule, "msg": msg, "sev": RULE_SEV[code]}
        for v in ("SIT2", "DM", "BLANK"):
            vr = (qcfg.get("views") or {}).get(v, {})
            if code in vr.get("skip", []):
                row[v] = "-"
            else:
                row[v] = vr.get("severity", {}).get(code, RULE_SEV[code])
        out.append(row)
    return out
