"""Tests for 3-stage clause anti-misalignment diff engine (app/doc_diff_engine.py)."""
from __future__ import annotations

from app.doc_diff_engine import diff_clause_lists


def _clause(cid: str, title: str, content: str, level: int = 2, page: str = "P.1") -> dict:
    return {
        "clause_id": cid,
        "norm_id": cid.lower(),
        "level": level,
        "title": title,
        "content": content,
        "page_start": 1,
        "page_end": 1,
        "page_range": page,
    }


def test_inserted_clause_shifts_subsequent_numbers_without_misalignment():
    """
    Core scenario from spec:
    - 4.1 unchanged
    - 4.2 numeric tightened (1000 N -> 1200 N) -> modified
    - New 4.3 inserted ("Battery Thermal Cut-off") -> added
    - Old 4.3 ("Handlebar Fatigue Test") shifts to New 4.4 (same content) -> renumbered (content_changed=False)
    - Old 4.4 ("Brake Endurance") shifts to New 4.5 (tweaked 50 cycles -> 60 cycles) -> renumbered (content_changed=True)
    - Old 4.5 ("Legacy Reflector Check") removed -> deleted
    """
    old_clauses = [
        _clause("4.1", "General Requirements", "All fasteners shall remain tight."),
        _clause("4.2", "Static Load Test", "Apply 1000 N downward force for 60 s."),
        _clause("4.3", "Handlebar Fatigue Test", "Apply 50000 alternating load cycles at 250 N."),
        _clause("4.4", "Brake Endurance", "Perform 50 consecutive wet braking stops."),
        _clause("4.5", "Legacy Reflector Check", "Rear reflector visibility at 20 degrees."),
    ]
    new_clauses = [
        _clause("4.1", "General Requirements", "All fasteners shall remain tight."),
        _clause("4.2", "Static Load Test", "Apply 1200 N downward force for 60 s."),
        _clause("4.3", "Battery Thermal Cut-off", "Lithium battery pack shall cut off above 60 °C."),
        _clause("4.4", "Handlebar Fatigue Test", "Apply 50000 alternating load cycles at 250 N."),
        _clause("4.5", "Brake Endurance", "Perform 60 consecutive wet braking stops."),
    ]

    stats, items = diff_clause_lists(old_clauses, new_clauses)
    assert stats == {
        "total": 6,
        "added": 1,
        "deleted": 1,
        "modified": 1,
        "renumbered": 2,
        "unchanged": 1,
        "changed_total": 5,
    }

    by_pair = {(it["old_clause_id"], it["new_clause_id"]): it for it in items}
    assert by_pair[("4.1", "4.1")]["status"] == "unchanged"

    mod_42 = by_pair[("4.2", "4.2")]
    assert mod_42["status"] == "modified"
    del_toks = [s["text"] for s in mod_42["content_segments"] if s["op"] == "delete"]
    ins_toks = [s["text"] for s in mod_42["content_segments"] if s["op"] == "insert"]
    assert "1000" in "".join(del_toks) and "1200" in "".join(ins_toks)

    assert by_pair[(None, "4.3")]["status"] == "added"
    assert by_pair[(None, "4.3")]["title"] == "Battery Thermal Cut-off"

    renum_43 = by_pair[("4.3", "4.4")]
    assert renum_43["status"] == "renumbered"
    assert renum_43["content_changed"] is False

    renum_44 = by_pair[("4.4", "4.5")]
    assert renum_44["status"] == "renumbered"
    assert renum_44["content_changed"] is True

    assert by_pair[("4.5", None)]["status"] == "deleted"


def test_in_place_total_rewrite_still_pairs_as_modified_via_fallback():
    """If clause 4.2 is completely rewritten in place with no shifted counterpart, Stage 2b pairs 4.2 <-> 4.2."""
    old_clauses = [
        _clause("4.1", "General", "General requirements text."),
        _clause("4.2", "Old Mechanical Check", "Legacy procedure using steel pendulum impactor."),
    ]
    new_clauses = [
        _clause("4.1", "General", "General requirements text."),
        _clause("4.2", "New Dynamic Drop Verification", "Modern accelerometer drop rig with digital telemetry."),
    ]
    stats, items = diff_clause_lists(old_clauses, new_clauses)
    assert stats["modified"] == 1
    assert stats["added"] == 0
    assert stats["deleted"] == 0
    mod = [it for it in items if it["status"] == "modified"][0]
    assert mod["old_clause_id"] == "4.2"
    assert mod["new_clause_id"] == "4.2"
