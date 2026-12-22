# -*- coding: utf-8 -*-
"""Rename rules shared by every batch rename: find / replace, prefix, suffix, case,
clean up, and what Revit will refuse. Pure Python, IronPython 2.7 safe.

Used by GUI/RenameDialog.py (Mana Views, Mana Styles), Mana Group, Mana Family and
the manage_groups AI tool. Test: dev/test_rename_dialog.py, dev/test_group_manager.py.
"""

# Revit rejects these in any element name.
ILLEGAL_CHARS = "\\:{}[]|;<>?`~"

CASE_KEEP = "Keep as is"
CASE_UPPER = "UPPERCASE"
CASE_LOWER = "lowercase"
CASE_TITLE = "Title Case"
CASE_SENTENCE = "Sentence case"

CASE_MODES = (CASE_KEEP, CASE_UPPER, CASE_LOWER, CASE_TITLE, CASE_SENTENCE)


def illegal_chars_in(name):
    """The forbidden characters present in name, in order, without repeats."""
    found = []
    for char in name or "":
        if char in ILLEGAL_CHARS and char not in found:
            found.append(char)
    return found


def clean_name(name):
    """Strip forbidden characters, collapse repeated spaces, trim the ends."""
    text = name or ""
    for char in ILLEGAL_CHARS:
        text = text.replace(char, "")
    while "  " in text:
        text = text.replace("  ", " ")
    return text.strip()


def apply_case(name, mode):
    """Apply one of the CASE_MODES to name."""
    if not name:
        return name
    if mode == CASE_UPPER:
        return name.upper()
    if mode == CASE_LOWER:
        return name.lower()
    if mode == CASE_TITLE:
        return " ".join(w[:1].upper() + w[1:].lower() if w else w
                        for w in name.split(" "))
    if mode == CASE_SENTENCE:
        return name[:1].upper() + name[1:].lower()
    return name


def build_new_name(current, find="", replace="", match_case=False,
                   prefix="", suffix="", case_mode=CASE_KEEP, cleanup=False):
    """Run the rename rules over one name and return the proposed result."""
    text = current or ""

    if find:
        if match_case:
            text = text.replace(find, replace or "")
        else:
            lowered = text.lower()
            needle = find.lower()
            out = []
            i = 0
            while True:
                hit = lowered.find(needle, i)
                if hit < 0:
                    out.append(text[i:])
                    break
                out.append(text[i:hit])
                out.append(replace or "")
                i = hit + len(needle)
            text = "".join(out)

    if prefix:
        text = prefix + text
    if suffix:
        text = text + suffix

    text = apply_case(text, case_mode)

    if cleanup:
        text = clean_name(text)
    return text


def name_problems(name):
    """Human-readable problems with a name — empty list when it is fine."""
    issues = []
    text = name or ""
    if not text.strip():
        issues.append("Empty name")
        return issues
    bad = illegal_chars_in(text)
    if bad:
        issues.append("Illegal characters %s" % " ".join(bad))
    if text != text.strip():
        issues.append("Leading/trailing spaces")
    if "  " in text:
        issues.append("Double spaces")
    return issues


def plan_rename(pairs):
    """Split `pairs` into what to reject, what to park, and what to write.

    Renaming is sequential, so A->B while B->A fails on whichever goes first:
    Revit will not accept a name another type still carries. The same is true of
    any longer cycle, and of a chain renamed in the wrong order. The fix is to
    park every name that is both wanted by one record and currently held by
    another on a temporary name first, then write the real names.

    Returns ``(rejected, parked, writes)``:
      rejected — [(record, message)] names that can never be written
      parked   — [record] records to give a temporary name first
      writes   — [(record, wanted)] in the order they should be written

    No Revit call here, so it is unit-tested outside Revit.
    """
    rejected = []
    writes = []
    for record, new_name in pairs or []:
        wanted = (new_name or "").strip()
        if not wanted:
            rejected.append((record, "Empty name"))
            continue
        if wanted == record.name:
            rejected.append((record, "Unchanged"))
            continue
        bad = illegal_chars_in(wanted)
        if bad:
            rejected.append((record, "Illegal %s" % " ".join(bad)))
            continue
        writes.append((record, wanted))

    # Current names of the records being written, so a wanted name can be told
    # apart from a name that is merely free.
    holder = {}
    for record, _wanted in writes:
        holder[(record.name or "").strip().lower()] = record

    parked = []
    for _record, wanted in writes:
        occupant = holder.get(wanted.lower())
        if occupant is not None and occupant not in parked:
            parked.append(occupant)

    return rejected, parked, writes


def rename_problems(old_names, new_names, scopes=None, taken=()):
    """Why each new name cannot be written: "" when it can.

    A name must be unique in its scope: `scopes` gives one key per row (the view type
    for views; None = one scope for all). `taken` holds the names of elements outside
    the batch: (scope, name), or plain names without scopes.
    """
    scopes = list(scopes) if scopes is not None else [None] * len(old_names)
    used = set()
    for entry in taken:
        scope, name = entry if isinstance(entry, tuple) else (None, entry)
        used.add((scope, (name or "").strip().lower()))
    wanted = {}
    keys = [(scope, (name or "").strip().lower()) for scope, name in zip(scopes, new_names)]
    for key in keys:
        wanted[key] = wanted.get(key, 0) + 1
    out = []
    for old, new, key in zip(old_names, new_names, keys):
        bad = illegal_chars_in(new)
        if not (new or "").strip():
            out.append("Empty name")
        elif bad:
            out.append("Illegal " + " ".join(bad))
        elif wanted[key] > 1:
            out.append("Same name twice")
        elif key in used and new != old:
            out.append("Name in use")
        else:
            out.append("")
    return out
