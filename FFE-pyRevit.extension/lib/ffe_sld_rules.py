# -*- coding: utf-8 -*-
"""Define single-line family matches, label sources and display formats.

Revit 2025/2026: keep exact names independent of project IDs and locale.
Pure IronPython 2.7 rules shared by the browser, Sync and regression tests.
"""
import re

PREFIX = u"FFE_SLD_"
BOARD = PREFIX + "SWB_NEW"
INFO = PREFIX + "SWB_INFO"
PANEL = PREFIX + "PANELBOARD"
ONE = PREFIX + "TRANSFORMER_1P"
THREE = PREFIX + "TRANSFORMER_3P"

# Order determines the anchor for multi-symbol placements.
FAMILIES = {
    "FFE_Transformer_Universal Single Phase": ("Transformers, 1-phase", (ONE,)),
    "FFE_Transformer_Universal": ("Transformers, 3-phase", (THREE,)),
    "FFE_Panelboard_Universal": ("Panelboards", (PANEL,)),
    "FFE_ATS_Universal": ("Transfer switches", (PREFIX + "ATS",)),
    "FFE_Distribution SB_Universal": ("Switchboards", (BOARD, INFO)),
    "FFE_EE_VFD": ("Variable frequency drives", (PREFIX + "VFD",)),
    "FFE_Disconnect Switches": ("Disconnects", (PREFIX + "DISCONNECT",)),
}
MAPPED = frozenset(role for group, roles in FAMILIES.values() for role in roles)

_TRANSFORMER = (("PRIMARY_VOLTAGE", "Primary Voltage"),
                ("KVA", "Transformer KVA"),
                ("SECONDARY_VOLTAGE", "Secondary Distribution System"))
_SYSTEM = (("VOLTAGE", "Distribution System"), ("WIRE_TYPE", "Distribution System"))
LABELS = {
    PANEL: _SYSTEM + (("PANEL_NAME", "Panel Name"), ("TRIP_RATING", "MCB Rating"),
                      ("BREAKER", "Mains Type"), ("KAIC", "Short Circuit Rating Comments"),
                      ("KISC", "KISC")),
    INFO: _SYSTEM + (("SWB_NAME", "Panel Name"), ("AMP_RATING", "Mains")),
    ONE: _TRANSFORMER,
    THREE: _TRANSFORMER,
}


def DraftTypes(names):
    """Show standard drawing states first, then any additional loaded types."""
    order = {"NORM": 0, "EXIST": 1, "EM": 2, "DEMO": 3}
    return sorted(names, key=lambda name: (order.get(name.upper(), 4), name.upper(), name))


def PhaseType(created, demolished):
    """Classify the equipment instance independently of the drafting view's phase."""
    new = ("new", "new construction")
    created = (created or u"").strip().lower()
    if created == "existing":
        return "DEMO" if (demolished or u"").strip().lower() in new else "EXIST"
    if created in new:
        return "NORM"
    return None


def EquipmentType(names, phaseType):
    """Keep exact loaded spelling and avoid substituting a different phase."""
    if not names:
        return None
    if not phaseType:
        return DraftTypes(names)[0]
    for name in names:
        if name.strip().upper() == phaseType:
            return name
    # A single generic type (for example a switchboard info block) is phase independent.
    if len(names) == 1:
        only = next(iter(names))
        if only.strip().upper() not in ("NORM", "EXIST", "DEMO", "EM"):
            return only
    return None


def GetVoltage(text):
    """Extract one voltage only. Avoid mistaking a wire or phase count for volts."""
    matches = re.findall(r"(?<![\d./])(\d+(?:\.\d+)?)\s*(?:Y?\s*/\s*(\d+(?:\.\d+)?)\s*V?|V)(?![A-Z\d])",
                         text.upper())
    if len(matches) != 1:
        return u""
    high, low = matches[0]
    return high + (u"/" + low if low else u"") + u"V"


def GetWireType(text, phases=None, wires=None):
    """Prefer the distribution system properties over spelling in a type name."""
    if not phases:
        matches = re.findall(u"([1-3])\\s*(?:PH(?:ASE)?|Φ|Ø)", text.upper())
        phases = matches[0] if len(matches) == 1 else None
    if not wires:
        matches = re.findall(r"(\d+)\s*W(?:IRE)?", text.upper())
        wires = matches[0] if len(matches) == 1 else None
    return u"{}Φ-{}W".format(phases, wires) if phases and wires else u""


def GetStatus(placements):
    """Surface partial or conflicting placements even alongside a complete one."""
    if not placements:
        return "Unplaced"
    if any(problem for ids, problem in placements):
        return "Incomplete"
    return "Placed"


def CheckRoles(expected, actual):
    """A repeated role could be a copied symbol. Never choose one by proximity."""
    if sorted(expected) != sorted(actual):
        raise ValueError("Missing, copied or mismatched detail. Expected {}".format(
            ", ".join(expected)))
