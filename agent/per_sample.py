"""One selection at a time: split a control's run by selection, and merge it back.

With several selections, each is tested on its own -- the evidence plan,
every test step and its own support -- before the next starts. The agent
then never has to work out which document belongs to which selection, and
each step reads only that selection's evidence.

The results come back either as one workbook per selection (each run's own
results, unchanged) or as one workbook for the control: each test step's
per-selection results merged into one conclusion, so the workpaper builder
-- which already handles several selections -- lays them out exactly as it
does for a run that tested them together.
"""

from __future__ import annotations

import copy
from typing import Any

from agent.schemas import ConclusionOutput, SamplePopulationManifest

_WORST = {"satisfied": 0, "insufficient_evidence": 1, "not_satisfied": 2}
_DONE = {"yes": 0, "not_applicable": 0, "partly": 1, "no": 2}
_CONFIDENCE = {"high": 0, "medium": 1, "low": 2}


def selections(manifests: dict[str, SamplePopulationManifest]) -> list[tuple[str, str]]:
    """[(sample_id, short label)] of the selections, in listing order -- read
    from the first test step's manifest (every step uses the same listing)."""
    if not manifests:
        return []
    first = next(iter(manifests.values()))
    out = []
    for item in first.samples:
        fields = [f"{v}" for k, v in (item.key_fields or {}).items() if str(v).strip()][:3]
        out.append((item.sample_id, " | ".join(fields) or item.identifying_details[:80]))
    return out


def same_selections_in_every_step(manifests: dict[str, SamplePopulationManifest]) -> bool:
    """Testing one selection at a time needs every step to list the same
    selections (one listing tab); steps using different tabs are tested together."""
    ids = [[s.sample_id for s in m.samples] for m in manifests.values()]
    return bool(ids) and all(i == ids[0] for i in ids)


def one_selection(manifests: dict[str, SamplePopulationManifest], sample_id: str) -> dict[str, SamplePopulationManifest]:
    """The manifests with only this selection."""
    out = {}
    for step, m in manifests.items():
        keep = [s for s in m.samples if s.sample_id == sample_id]
        out[step] = m.model_copy(update={"samples": keep, "sample_size": len(keep)})
    return out


def _prefix_ids(c: ConclusionOutput, tag: str) -> ConclusionOutput:
    """Evidence ids are numbered per run (ev_0001...): prefixed per selection
    so two runs' ids never collide once merged."""
    ren = {e.evidence_id: f"{tag}{e.evidence_id}" for e in c.evidence_citations}
    cits = [e.model_copy(update={"evidence_id": ren[e.evidence_id]}) for e in c.evidence_citations]
    attrs = [a.model_copy(update={"evidence_ids": [ren.get(x, f"{tag}{x}") for x in a.evidence_ids]})
             for a in c.attribute_results]
    return c.model_copy(update={"evidence_citations": cits, "attribute_results": attrs})


def merge_conclusions(parts: list[tuple[str, ConclusionOutput]]) -> ConclusionOutput:
    """One test step's results for several selections (label, conclusion),
    as one conclusion: the worst result; everything listed per selection."""
    if len(parts) == 1:
        return parts[0][1]
    tagged = [(label, _prefix_ids(c, f"s{i + 1}_")) for i, (label, c) in enumerate(parts)]
    cs = [c for _l, c in tagged]

    def each(field: str) -> str:
        return "\n".join(f"Selection {label}: {getattr(c, field)}" for label, c in tagged if getattr(c, field).strip())

    def listed(field: str) -> list[str]:
        return [f"Selection {label}: {x}" for label, c in tagged for x in getattr(c, field)]

    basis = ("CY evidence inferred" if any(c.conclusion_basis == "CY evidence inferred" for c in cs)
             else "PY comparison" if any(c.conclusion_basis == "PY comparison" for c in cs)
             else "CY evidence direct")
    procedures: dict[str, Any] = {}
    for label, c in tagged:
        for p in c.py_procedures:
            # Only the fields this version's records have ("ties" came later:
            # merging assumed it and a two-selection run failed at the end).
            has_ties = "ties" in type(p).model_fields
            got = procedures.get(p.procedure_id)
            if got is None:
                first_p = {"items": f"Selection {label}: {p.items}" if p.items else "",
                           "how": f"Selection {label}: {p.how}" if p.how else ""}
                if has_ties:
                    first_p["ties"] = list(p.ties)
                procedures[p.procedure_id] = p.model_copy(update=first_p)
                continue
            done = p.done if _DONE.get(p.done, 0) > _DONE.get(got.done, 0) else got.done
            more = {"done": done,
                    "items": "; ".join(x for x in (got.items, f"Selection {label}: {p.items}" if p.items else "") if x),
                    "how": "; ".join(x for x in (got.how, f"Selection {label}: {p.how}" if p.how else "") if x)}
            if has_ties:
                more["ties"] = list(got.ties) + list(p.ties)
            procedures[p.procedure_id] = got.model_copy(update=more)
    coverage = None
    covs = [c.sample_coverage for c in cs if c.sample_coverage is not None]
    if covs:
        req, found = sum(x.total_required for x in covs), sum(x.total_found for x in covs)
        coverage = covs[0].model_copy(update={
            "total_required": req, "total_found": found, "missing": [m for x in covs for m in x.missing],
            "coverage_pct": round(100.0 * found / req, 1) if req else 100.0, "complete": all(x.complete for x in covs)})
    rows: dict[tuple[str, str], set[int]] = {}
    for c in cs:
        for r in c.relied_rows:
            rows.setdefault((r["source_file"], r["sheet"]), set()).update(r.get("rows", []))
    first = cs[0]
    merged = first.model_copy(update={
        "conclusion": max((c.conclusion for c in cs), key=lambda x: _WORST[x]),
        "narrative": each("narrative"),
        "evidence_citations": [e for c in cs for e in c.evidence_citations],
        "procedures_performed": listed("procedures_performed"),
        "sample_results": [r for c in cs for r in c.sample_results],
        "attribute_results": [a for c in cs for a in c.attribute_results],
        "exceptions": listed("exceptions"),
        "additional_support_requests": listed("additional_support_requests"),
        "confidence": max((c.confidence for c in cs), key=lambda x: _CONFIDENCE[x]),
        "confidence_rationale": each("confidence_rationale"),
        "conclusion_basis": basis,
        "py_comparison": each("py_comparison"),
        "judgment_notes": each("judgment_notes"),
        "py_procedures": list(procedures.values()),
        "sample_coverage": coverage,
        "model_metadata": first.model_metadata.model_copy(update={
            "tool_call_count": sum(c.model_metadata.tool_call_count for c in cs)}),
        "relied_rows": [{"source_file": f, "sheet": sh, "rows": sorted(r)} for (f, sh), r in sorted(rows.items())],
    })
    # The merged record must pass the same checks as any conclusion.
    return ConclusionOutput.model_validate(merged.model_dump())


def merge_results(per_selection: list[tuple[str, dict[str, dict]]]) -> dict[str, dict]:
    """{step: result} for the control, from [(selection label, {step: result})].
    A step that did not finish for a selection is recorded as an exception
    on that selection, so the workbook never reads as if it had been tested."""
    steps: list[str] = []
    for _label, results in per_selection:
        for s in results:
            if s not in steps:
                steps.append(s)
    out: dict[str, dict] = {}
    for step in steps:
        done = [(label, r[step]["conclusion"]) for label, r in per_selection
                if step in r and r[step].get("conclusion") is not None]
        failed = [(label, (r.get(step) or {}).get("error", "not run")) for label, r in per_selection
                  if step not in r or r[step].get("conclusion") is None]
        if not done:
            out[step] = {"error": "; ".join(f"Selection {label}: {e}" for label, e in failed)}
            continue
        merged = merge_conclusions(done)
        if failed:
            merged = merged.model_copy(update={
                "conclusion": "insufficient_evidence" if merged.conclusion == "satisfied" else merged.conclusion,
                "exceptions": list(merged.exceptions) + [
                    f"Selection {label}: this step did not finish ({e}) -- not tested" for label, e in failed]})
        out[step] = {"conclusion": merged, "audit_log": [x for _l, r in per_selection
                                                          for x in (r.get(step) or {}).get("audit_log", [])]}
    return out


def merge_evidence_maps(maps: list[dict]) -> dict | None:
    """One evidence plan for the control: each piece of last year's evidence
    with every selection's file(s) for it."""
    maps = [m for m in maps if isinstance(m, dict) and "failed" not in m]
    if not maps:
        return None
    merged = copy.deepcopy(maps[0])
    for m in maps[1:]:
        by_id = {e.get("id"): e for e in merged.get("evidence", [])}
        for e in m.get("evidence", []) or []:
            mine = by_id.get(e.get("id"))
            if mine is None:
                merged.setdefault("evidence", []).append(copy.deepcopy(e))
                continue
            have = {(c.get("file"), c.get("sheet")) for c in mine.get("cy", [])}
            mine.setdefault("cy", []).extend(c for c in e.get("cy", []) or [] if (c.get("file"), c.get("sheet")) not in have)
        for key in ("ignored_cy", "notes", "external_links"):
            for x in m.get(key, []) or []:
                if x not in merged.setdefault(key, []):
                    merged[key].append(x)
    return merged


__all__ = ["selections", "same_selections_in_every_step", "one_selection", "merge_conclusions", "merge_results",
           "merge_evidence_maps"]
