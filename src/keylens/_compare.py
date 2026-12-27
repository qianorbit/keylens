"""keylens._compare - display/default/str group comparison on top of _native.

compare(cells, nleft, modes, max_examples) -> (summary, pairs, profiles)

Takes the first three items of keylens._reader.read_inputs(...) plus a bounded,
non-negative example cap. Reader group ids follow the reader convention: 0 =
pandas null, positive ints = cross-table groups shared by the two files.

Rules
-----
* display ids come from _native.labels: 0 = indeterminate, blanks get a unique
  positive id per row, equal displays share one positive id.
* each usable mode is shifted by +1 (the null group becomes id 1) so every mode
  id is positive; display is the reference grouping.
* FALSE_MATCH  = a pair equal in a mode but unequal in display -> diff(mode, display)
* MISSED_MATCH = a pair equal in display but unequal in a mode -> diff(display, mode)
* with both modes usable, the joint group J encodes (default_id, str_id) tuples
  as positive ints: false union = FP(default) + FP(str) - FP(joint) and
  missed union = diff(display, J); disabled modes contribute nothing and with
  every mode disabled the top-level error counts are None.
* matches include null-vs-null pairs; false/missed analysis only involves rows
  with a determinable display (diff ignores rows whose id is 0).
* excluded_rows counts the indeterminate rows (display id 0); blank-key rows
  keep a unique display id and take part in the false-match analysis.
"""
from __future__ import annotations

from . import _native

__all__ = ["compare"]

_MODE_NAMES = ("default", "str")
_FALSE = "FALSE_MATCH"
_MISSED = "MISSED_MATCH"


def _joint_ids(a, b):
    """Encode (a, b) tuples as positive ids, first-seen order (deterministic)."""
    codes = {}
    out = []
    for x, y in zip(a, b):
        key = (x, y)
        code = codes.get(key)
        if code is None:
            code = len(codes) + 1
            codes[key] = code
        out.append(code)
    return out


def _null_matches(ids, counts, cells, mode):
    """Count matched pairs for each distinct key containing a pandas null."""
    seen = set()
    total = 0
    for i, gid in enumerate(ids):
        if gid not in seen and (gid == 1 or mode in cells[i].get("_null_modes", ())):
            seen.add(gid)
            left, right = counts[i]
            total += left * right
    return total


def compare(cells, nleft, modes, max_examples):
    """Audit reader output; return (summary, pairs, profiles).

    summary holds the public fields (without the read errors); pairs is the
    deduplicated list of (code, i, j, modes) tuples with global cell indices and
    at most max_examples entries per code; profiles maps each usable grouping
    name to (ids, per-row counts) and only contains usable groupings.
    """
    if not isinstance(cells, (list, tuple)):
        raise ValueError("cells must be a list, got %s" % type(cells).__name__)
    cells = list(cells)
    n = len(cells)
    if isinstance(nleft, bool) or not isinstance(nleft, int):
        raise ValueError("nleft must be an int, got %s" % type(nleft).__name__)
    if not 0 <= nleft <= n:
        raise ValueError("nleft %d is out of range for %d cells" % (nleft, n))
    if isinstance(max_examples, bool) or not isinstance(max_examples, int) or max_examples < 0:
        raise ValueError("max_examples must be a non-negative int, got %r" % (max_examples,))
    if not isinstance(modes, dict):
        raise ValueError("modes must be a dict, got %s" % type(modes).__name__)

    display = _native.labels(cells)

    positive = {}
    for name in _MODE_NAMES:
        raw = modes.get(name)
        if raw is None:
            continue
        if not isinstance(raw, (list, tuple)) or len(raw) != n:
            raise ValueError("modes[%r] must be a list of %d ids, got %s"
                             % (name, n, type(raw).__name__))
        for idx, value in enumerate(raw):
            if isinstance(value, bool) or not isinstance(value, int) or value < 0 or value >= _native.MAX_ID:
                raise ValueError("modes[%r][%d] must be a non-negative int below the native id limit, got %r"
                                 % (name, idx, value))
        positive[name] = [value + 1 for value in raw]
    available = [name for name in _MODE_NAMES if name in positive]

    # In a clean workbook the display groups and imported groups frequently
    # describe the exact same partition. Compare the complete ID columns,
    # not their totals or a sample: the equality proof permits reuse of
    # the native group result and proves there can be no differing row pair.
    # Imported ids are shifted one to reserve the null id; a display with
    # unknown (0) entries is not eligible for the display-offset shortcut.
    shifted_display = [v + 1 for v in display] if 0 not in display else None
    display_equivalent = {
        name: positive[name] == display
        or (shifted_display is not None and positive[name] == shifted_display)
        for name in available
    }
    group_stats = {"display": _native.stats(display, nleft)}
    representatives = {}
    for name in available:
        previous = next((other for other in representatives
                         if positive[name] == positive[other]), None)
        if display_equivalent[name]:
            prior = "display"
        else:
            prior = previous
        if prior is None:
            group_stats[name] = _native.stats(positive[name], nleft)
        else:
            # Independent lists of immutable count pairs preserve report isolation.
            shared = group_stats[prior]
            group_stats[name] = dict(shared, counts=shared["counts"].copy())
        representatives[name] = previous

    profiles = {"display": (display, group_stats["display"]["counts"])}
    for name in available:
        profiles[name] = (positive[name], group_stats[name]["counts"])

    false_diff = {}
    missed_diff = {}
    for name in available:
        if display_equivalent[name]:
            false_diff[name] = (0, [])
            missed_diff[name] = (0, [])
        elif representatives[name] is not None:
            prior = representatives[name]
            false_diff[name] = false_diff[prior]
            missed_diff[name] = missed_diff[prior]
        else:
            false_diff[name] = _native.diff(positive[name], display, nleft, max_examples)
            missed_diff[name] = _native.diff(display, positive[name], nleft, max_examples)

    if not available:
        false_total = None
        missed_total = None
    elif len(available) == 1:
        only = available[0]
        false_total = false_diff[only][0]
        missed_total = missed_diff[only][0]
    else:
        first, second = available
        if positive[first] == positive[second] or display_equivalent[second]:
            false_total, missed_total = false_diff[first][0], missed_diff[first][0]
        elif display_equivalent[first]:
            false_total, missed_total = false_diff[second][0], missed_diff[second][0]
        else:
            joint = _joint_ids(positive[first], positive[second])
            joint_false_total = _native.diff(joint, display, nleft, 0)[0]
            joint_missed_total = _native.diff(display, joint, nleft, 0)[0]
            false_total = false_diff[first][0] + false_diff[second][0] - joint_false_total
            missed_total = joint_missed_total

    # only indeterminate rows are excluded; blank-key rows keep a unique display id
    excluded = sum(1 for display_id in display if display_id == 0)

    stats_display = group_stats["display"]
    modes_summary = {
        "display": {
            "matches": stats_display["matches"],
            "false_matches": 0,
            "missed_matches": 0,
            "null_matches": 0,
            "extra_rows": stats_display["extra_rows"],
            "duplicate_left": stats_display["duplicate_left"],
            "duplicate_right": stats_display["duplicate_right"],
        }
    }
    for name in available:
        st = group_stats[name]
        modes_summary[name] = {
            "matches": st["matches"],
            "false_matches": false_diff[name][0],
            "missed_matches": missed_diff[name][0],
            "null_matches": _null_matches(positive[name], st["counts"], cells, name),
            "extra_rows": st["extra_rows"],
            "duplicate_left": st["duplicate_left"],
            "duplicate_right": st["duplicate_right"],
        }

    summary = {
        "left_rows": nleft,
        "right_rows": n - nleft,
        "expected_pairs": stats_display["matches"],
        "false_matches": false_total,
        "missed_matches": missed_total,
        "excluded_rows": excluded,
        "modes": modes_summary,
    }

    false_pairs = []
    seen = set()
    for name in available:
        for i, j in false_diff[name][1]:
            if (i, j) in seen:
                continue
            seen.add((i, j))
            if len(false_pairs) < max_examples:
                pair_modes = [m for m in available
                              if positive[m][i] == positive[m][j] and display[i] != display[j]]
                false_pairs.append((_FALSE, i, j, pair_modes))

    missed_pairs = []
    seen = set()
    for name in available:
        for i, j in missed_diff[name][1]:
            if (i, j) in seen:
                continue
            seen.add((i, j))
            if len(missed_pairs) < max_examples:
                pair_modes = [m for m in available
                              if display[i] == display[j] and positive[m][i] != positive[m][j]]
                missed_pairs.append((_MISSED, i, j, pair_modes))

    pairs = false_pairs + missed_pairs
    return summary, pairs, profiles
