#!/usr/bin/env python3
"""
PowerPoint OOXML Motion Engine for xiangzi-ppt-master.

Provides a clean, repair-popup-free API on top of python-pptx slides for:
  1. Morph transitions (p159:morph) and standard slide transitions.
  2. High-craft intra-slide micro-choreography (silky_rise, silky_glide,
     stagger_rise, stagger_wipe, scale_in, pop_in, spin, grow_shrink) with
     millisecond-precision stagger delays and accel/decel easing curves.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Iterable, Sequence

from lxml import etree as LET

PML_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
P159_NS = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"

NSMAP_SLD = {"p": PML_NS, "mc": MC_NS, "p14": P14_NS, "p159": P159_NS}

_WIPE_SUBTYPES = {
    # OOXML wipe(<dir>) names the ORIGIN edge. Verified in PowerPoint 2021:
    # presetSubtype 8 / wipe(left) reveals from the left edge toward the right.
    "from_top": ("1", "wipe(up)"),
    "from_right": ("2", "wipe(right)"),
    "from_bottom": ("4", "wipe(down)"),
    "from_left": ("8", "wipe(left)"),
    # Travel-direction aliases (where the reveal moves TO)
    "to_right": ("8", "wipe(left)"),
    "to_left": ("2", "wipe(right)"),
    "to_top": ("4", "wipe(down)"),
    "to_bottom": ("1", "wipe(up)"),
}

DRAWINGML_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _set_font_element(font_obj, family_name: str, size_pt: float | None, bold: bool | None, italic: bool | None, color_rgb) -> None:
    from pptx.util import Pt

    font_obj.name = family_name
    if size_pt is not None:
        font_obj.size = Pt(size_pt)
    if bold is not None:
        font_obj.bold = bold
    if italic is not None:
        font_obj.italic = italic
    if color_rgb is not None:
        font_obj.color.rgb = color_rgb

    r_pr = font_obj._element
    for tag in ("latin", "ea", "cs"):
        el = r_pr.find(_qn(DRAWINGML_NS, tag))
        if el is None:
            el = LET.SubElement(r_pr, _qn(DRAWINGML_NS, tag))
        el.set("typeface", family_name)


def apply_font(
    target,
    family_name: str,
    size_pt: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color_rgb=None,
) -> None:
    """
    Set font family on BOTH Latin (a:latin) and East Asian (a:ea) XML nodes.
    Supports Paragraph, Run, or Font objects. Writing both defRPr and run rPr
    prevents PowerPoint from silently falling back to Microsoft YaHei/DengXian.
    """
    if hasattr(target, "runs"):
        _set_font_element(target.font, family_name, size_pt, bold, italic, color_rgb)
        for run in target.runs:
            _set_font_element(run.font, family_name, size_pt, bold, italic, color_rgb)
    elif hasattr(target, "font"):
        _set_font_element(target.font, family_name, size_pt, bold, italic, color_rgb)
    else:
        _set_font_element(target, family_name, size_pt, bold, italic, color_rgb)


def _qn(ns: str, local: str) -> str:
    return f"{{{ns}}}{local}"


def _spd_from_ms(ms: int) -> str:
    if ms <= 450:
        return "fast"
    if ms <= 900:
        return "med"
    return "slow"


def _clear_transition_nodes(sld: LET._Element) -> None:
    for child in list(sld):
        if child.tag == _qn(PML_NS, "transition"):
            sld.remove(child)
        elif child.tag == _qn(MC_NS, "AlternateContent"):
            # Only remove AlternateContent blocks that wrap <p:transition>
            if child.find(f".//{_qn(PML_NS, 'transition')}") is not None:
                sld.remove(child)


def _insert_transition_node(sld: LET._Element, node: LET._Element) -> None:
    _clear_transition_nodes(sld)
    clr_map = sld.find(_qn(PML_NS, "clrMapOvr"))
    if clr_map is not None:
        idx = list(sld).index(clr_map) + 1
        sld.insert(idx, node)
        return
    c_sld = sld.find(_qn(PML_NS, "cSld"))
    idx = (list(sld).index(c_sld) + 1) if c_sld is not None else 0
    sld.insert(idx, node)


def enable_morph(
    slide,
    duration_s: float = 0.85,
    option: str = "byObject",
    advance_after_s: float | None = None,
) -> None:
    """Enable PowerPoint Smooth Morph transition on a python-pptx Slide."""
    if option not in ("byObject", "byWord", "byChar"):
        raise ValueError(f"Invalid morph option: {option}")
    dur_ms = max(100, int(round(duration_s * 1000)))
    spd = _spd_from_ms(dur_ms)

    trans_attrs = {"spd": spd, _qn(P14_NS, "dur"): str(dur_ms)}
    fb_attrs = {"spd": spd}
    if advance_after_s is not None:
        adv_ms = str(max(0, int(round(advance_after_s * 1000))))
        trans_attrs["advTm"] = adv_ms
        fb_attrs["advTm"] = adv_ms

    ac = LET.Element(_qn(MC_NS, "AlternateContent"), nsmap={"mc": MC_NS, "p14": P14_NS, "p159": P159_NS})
    choice = LET.SubElement(ac, _qn(MC_NS, "Choice"), {"Requires": "p159"})
    t_node = LET.SubElement(choice, _qn(PML_NS, "transition"), trans_attrs)
    LET.SubElement(t_node, _qn(P159_NS, "morph"), {"option": option})

    fb = LET.SubElement(ac, _qn(MC_NS, "Fallback"))
    t_fb = LET.SubElement(fb, _qn(PML_NS, "transition"), fb_attrs)
    LET.SubElement(t_fb, _qn(PML_NS, "fade"))

    _insert_transition_node(slide._element, ac)


def set_transition(
    slide,
    kind: str = "fade",
    duration_s: float = 0.50,
    direction: str = "r",
    advance_after_s: float | None = None,
) -> None:
    """Apply a standard PowerPoint slide transition ('fade', 'push', 'wipe', 'cut', 'none')."""
    sld = slide._element
    if kind == "none":
        _clear_transition_nodes(sld)
        return

    dur_ms = max(50, int(round(duration_s * 1000)))
    spd = _spd_from_ms(dur_ms)
    attrs = {"spd": spd, _qn(P14_NS, "dur"): str(dur_ms)}
    if advance_after_s is not None:
        attrs["advTm"] = str(max(0, int(round(advance_after_s * 1000))))

    t_node = LET.Element(_qn(PML_NS, "transition"), attrs, nsmap={"p14": P14_NS})
    if kind == "fade":
        LET.SubElement(t_node, _qn(PML_NS, "fade"))
    elif kind == "push":
        LET.SubElement(t_node, _qn(PML_NS, "push"), {"dir": direction})
    elif kind == "wipe":
        LET.SubElement(t_node, _qn(PML_NS, "wipe"), {"dir": direction})
    elif kind == "cut":
        LET.SubElement(t_node, _qn(PML_NS, "cut"), {"thruBlk": "0"})
    else:
        raise ValueError(f"Unsupported simple transition kind: {kind}")

    _insert_transition_node(sld, t_node)


@dataclass
class _Cue:
    shape_id: int
    trigger: str  # 'with_previous' | 'after_previous' | 'on_click'
    delay_ms: int
    duration_ms: int
    kind: str
    params: dict


class SlideChoreographer:
    """
    Build millisecond-accurate intra-slide animation choreography for a Slide.

    Usage:
        c = SlideChoreographer(slide)
        c.silky_rise(title_shape, dy_pct=0.05, duration_s=0.48, delay_ms=0)
        c.stagger_rise([card1, card2, card3], step_ms=80, start_delay_ms=120)
        c.apply()
    """

    def __init__(self, slide) -> None:
        self.slide = slide
        self.cues: list[_Cue] = []

    @staticmethod
    def _spid(shape_or_id) -> int:
        return int(shape_or_id.shape_id if hasattr(shape_or_id, "shape_id") else shape_or_id)

    def fade_in(
        self,
        shape,
        duration_s: float = 0.40,
        delay_ms: int = 0,
        trigger: str = "with_previous",
    ) -> "SlideChoreographer":
        self.cues.append(
            _Cue(self._spid(shape), trigger, max(0, delay_ms), max(50, int(duration_s * 1000)), "fade_in", {})
        )
        return self

    def silky_rise(
        self,
        shape,
        dy_pct: float = 0.05,
        duration_s: float = 0.48,
        delay_ms: int = 0,
        decel: float = 0.85,
        accel: float = 0.0,
        trigger: str = "with_previous",
    ) -> "SlideChoreographer":
        """Keynote-grade subtle upward rise + simultaneous fade + strong Ease-Out deceleration."""
        return self.silky_glide(
            shape,
            dx_pct=0.0,
            dy_pct=dy_pct,
            duration_s=duration_s,
            delay_ms=delay_ms,
            decel=decel,
            accel=accel,
            trigger=trigger,
        )

    def silky_glide(
        self,
        shape,
        dx_pct: float = 0.05,
        dy_pct: float = 0.0,
        duration_s: float = 0.48,
        delay_ms: int = 0,
        decel: float = 0.85,
        accel: float = 0.0,
        trigger: str = "with_previous",
    ) -> "SlideChoreographer":
        """Short-distance glide from (dx_pct, dy_pct) offset to resting position + fade."""
        dur_ms = max(80, int(round(duration_s * 1000)))
        fade_ms = max(80, min(dur_ms, int(round(dur_ms * 0.80))))
        spid = self._spid(shape)
        # Put fade first (with requested trigger), then motion path on the same offset
        self.cues.append(_Cue(spid, trigger, max(0, delay_ms), fade_ms, "fade_in", {}))
        path_trigger = "with_previous" if trigger != "on_click" else "with_previous"
        self.cues.append(
            _Cue(
                spid,
                path_trigger,
                0 if trigger == "on_click" else max(0, delay_ms),
                dur_ms,
                "motion_path",
                {"dx": dx_pct, "dy": dy_pct, "accel": accel, "decel": decel},
            )
        )
        return self

    def stagger_rise(
        self,
        shapes: Sequence,
        step_ms: int = 85,
        dy_pct: float = 0.05,
        duration_s: float = 0.45,
        start_delay_ms: int = 0,
        decel: float = 0.85,
        trigger: str = "with_previous",
    ) -> "SlideChoreographer":
        for i, shp in enumerate(shapes):
            row_trigger = trigger if i == 0 else "with_previous"
            self.silky_rise(
                shp,
                dy_pct=dy_pct,
                duration_s=duration_s,
                delay_ms=start_delay_ms + i * step_ms,
                decel=decel,
                trigger=row_trigger,
            )
        return self

    def wipe(
        self,
        shape,
        direction: str = "from_left",
        duration_s: float = 0.45,
        delay_ms: int = 0,
        decel: float = 0.70,
        trigger: str = "with_previous",
    ) -> "SlideChoreographer":
        if direction not in _WIPE_SUBTYPES:
            raise ValueError(f"Unsupported wipe direction: {direction}")
        self.cues.append(
            _Cue(
                self._spid(shape),
                trigger,
                max(0, delay_ms),
                max(50, int(round(duration_s * 1000))),
                "wipe",
                {"direction": direction, "decel": decel},
            )
        )
        return self

    def stagger_wipe(
        self,
        shapes: Sequence,
        direction: str = "from_left",
        step_ms: int = 110,
        duration_s: float = 0.48,
        start_delay_ms: int = 0,
        decel: float = 0.70,
        trigger: str = "with_previous",
    ) -> "SlideChoreographer":
        for i, shp in enumerate(shapes):
            row_trigger = trigger if i == 0 else "with_previous"
            self.wipe(
                shp,
                direction=direction,
                duration_s=duration_s,
                delay_ms=start_delay_ms + i * step_ms,
                decel=decel,
                trigger=row_trigger,
            )
        return self

    def scale_in(
        self,
        shape,
        start_ratio: float = 0.85,
        duration_s: float = 0.40,
        delay_ms: int = 0,
        decel: float = 0.80,
        with_fade: bool = True,
        trigger: str = "with_previous",
    ) -> "SlideChoreographer":
        dur_ms = max(80, int(round(duration_s * 1000)))
        spid = self._spid(shape)
        self.cues.append(
            _Cue(
                spid,
                trigger,
                max(0, delay_ms),
                dur_ms,
                "scale_in",
                {"start_ratio": start_ratio, "decel": decel},
            )
        )
        if with_fade:
            self.cues.append(
                _Cue(
                    spid,
                    "with_previous",
                    0 if trigger == "on_click" else max(0, delay_ms),
                    max(60, int(round(dur_ms * 0.75))),
                    "fade_in",
                    {},
                )
            )
        return self

    def pop_in(
        self,
        shape,
        duration_s: float = 0.28,
        delay_ms: int = 0,
        bounce: float = 0.35,
        trigger: str = "with_previous",
    ) -> "SlideChoreographer":
        """Crisp elastic pop entrance for energetic / variety-style decks."""
        dur_ms = max(80, int(round(duration_s * 1000)))
        spid = self._spid(shape)
        self.cues.append(
            _Cue(
                spid,
                trigger,
                max(0, delay_ms),
                dur_ms,
                "scale_in",
                {"start_ratio": 0.45, "decel": 0.0, "bounce": bounce},
            )
        )
        self.cues.append(
            _Cue(
                spid,
                "with_previous",
                0 if trigger == "on_click" else max(0, delay_ms),
                max(60, int(round(dur_ms * 0.55))),
                "fade_in",
                {},
            )
        )
        return self

    def spin(
        self,
        shape,
        degrees: float = 360.0,
        duration_s: float = 1.0,
        delay_ms: int = 0,
        accel: float = 0.0,
        decel: float = 0.0,
        repeat_indefinite: bool = False,
        trigger: str = "with_previous",
    ) -> "SlideChoreographer":
        self.cues.append(
            _Cue(
                self._spid(shape),
                trigger,
                max(0, delay_ms),
                max(80, int(round(duration_s * 1000))),
                "spin",
                {"degrees": degrees, "accel": accel, "decel": decel, "repeat_indefinite": repeat_indefinite},
            )
        )
        return self

    def grow_shrink(
        self,
        shape,
        scale: float = 1.08,
        duration_s: float = 0.32,
        delay_ms: int = 0,
        auto_reverse: bool = True,
        decel: float = 0.60,
        trigger: str = "with_previous",
    ) -> "SlideChoreographer":
        self.cues.append(
            _Cue(
                self._spid(shape),
                trigger,
                max(0, delay_ms),
                max(60, int(round(duration_s * 1000))),
                "grow_shrink",
                {"scale": scale, "auto_reverse": auto_reverse, "decel": decel},
            )
        )
        return self

    def exit_fade(
        self,
        shape,
        duration_s: float = 0.35,
        delay_ms: int = 0,
        trigger: str = "with_previous",
    ) -> "SlideChoreographer":
        self.cues.append(
            _Cue(
                self._spid(shape),
                trigger,
                max(0, delay_ms),
                max(50, int(round(duration_s * 1000))),
                "exit_fade",
                {},
            )
        )
        return self

    def apply(self) -> None:
        if not self.cues:
            return
        sld = self.slide._element
        # Remove old timing nodes
        for child in list(sld):
            if child.tag == _qn(PML_NS, "timing"):
                sld.remove(child)
            elif child.tag == _qn(MC_NS, "AlternateContent") and child.find(f".//{_qn(PML_NS, 'timing')}") is not None:
                sld.remove(child)

        # Compute click groups + start offsets cleanly
        # Note: within a click group, when a cue has trigger=='with_previous' after an 'on_click',
        # delay=0 starts simultaneously with that click cue. For slide-entry cues, wrapper offset handles stagger.
        groups: list[list[tuple[_Cue, int]]] = []
        prev_start = 0
        prev_dur = 0
        for idx, cue in enumerate(self.cues):
            if idx == 0 or cue.trigger == "on_click":
                groups.append([])
                offset = 0 if cue.trigger == "on_click" else cue.delay_ms
                prev_start = 0
                prev_dur = cue.duration_ms
                groups[-1].append((cue, offset))
            elif cue.trigger == "with_previous":
                offset = prev_start + cue.delay_ms
                groups[-1].append((cue, offset))
                prev_dur = max(prev_dur, cue.duration_ms)
            else:  # after_previous
                offset = prev_start + prev_dur + cue.delay_ms
                prev_start = offset
                prev_dur = cue.duration_ms
                groups[-1].append((cue, offset))

        next_id = 3
        uses_p14_bounce = any(c.params.get("bounce") for c in self.cues)

        def alloc_id() -> int:
            nonlocal next_id
            val = next_id
            next_id += 1
            return val

        def make_sp_tgt(parent: LET._Element, spid: int) -> None:
            tgt = LET.SubElement(parent, _qn(PML_NS, "tgtEl"))
            LET.SubElement(tgt, _qn(PML_NS, "spTgt"), {"spid": str(spid)})

        def make_visibility_set(parent: LET._Element, spid: int, val: str, set_delay: int = 0) -> None:
            s = LET.SubElement(parent, _qn(PML_NS, "set"))
            bhvr = LET.SubElement(s, _qn(PML_NS, "cBhvr"))
            ctn = LET.SubElement(bhvr, _qn(PML_NS, "cTn"), {"id": str(alloc_id()), "dur": "1", "fill": "hold"})
            st = LET.SubElement(ctn, _qn(PML_NS, "stCondLst"))
            LET.SubElement(st, _qn(PML_NS, "cond"), {"delay": str(set_delay)})
            make_sp_tgt(bhvr, spid)
            al = LET.SubElement(bhvr, _qn(PML_NS, "attrNameLst"))
            LET.SubElement(al, _qn(PML_NS, "attrName")).text = "style.visibility"
            to = LET.SubElement(s, _qn(PML_NS, "to"))
            LET.SubElement(to, _qn(PML_NS, "strVal"), {"val": val})

        def build_row(cue: _Cue, node_type: str, row_delay_ms: int) -> LET._Element:
            row_id = alloc_id()
            attrs = {
                "id": str(row_id),
                "fill": "hold",
                "grpId": "0",
                "nodeType": node_type,
            }
            accel_v = max(0, min(100000, int(round(float(cue.params.get("accel", 0.0)) * 100000))))
            decel_v = max(0, min(100000, int(round(float(cue.params.get("decel", 0.0)) * 100000))))
            if accel_v + decel_v > 100000:
                decel_v = 100000 - accel_v
            bounce_v = cue.params.get("bounce")
            if bounce_v:
                decel_v = 0
                attrs[_qn(P14_NS, "presetBounceEnd")] = str(int(round(float(bounce_v) * 100000)))
            if accel_v:
                attrs["accel"] = str(accel_v)
            if decel_v:
                attrs["decel"] = str(decel_v)
            if cue.params.get("auto_reverse"):
                attrs["autoRev"] = "1"
            if cue.params.get("repeat_indefinite"):
                attrs["repeatCount"] = "indefinite"

            if cue.kind == "fade_in":
                attrs.update({"presetID": "10", "presetClass": "entr", "presetSubtype": "0"})
            elif cue.kind == "wipe":
                sub, _ = _WIPE_SUBTYPES[cue.params["direction"]]
                attrs.update({"presetID": "22", "presetClass": "entr", "presetSubtype": sub})
            elif cue.kind == "scale_in":
                attrs.update({"presetID": "23", "presetClass": "entr", "presetSubtype": "272"})
            elif cue.kind == "motion_path":
                attrs.update({"presetID": "64", "presetClass": "path", "presetSubtype": "0"})
            elif cue.kind == "spin":
                attrs.update({"presetID": "8", "presetClass": "emph", "presetSubtype": "0"})
            elif cue.kind == "grow_shrink":
                attrs.update({"presetID": "6", "presetClass": "emph", "presetSubtype": "0"})
            elif cue.kind == "exit_fade":
                attrs.update({"presetID": "10", "presetClass": "exit", "presetSubtype": "0"})

            row = LET.Element(_qn(PML_NS, "cTn"), attrs)
            st = LET.SubElement(row, _qn(PML_NS, "stCondLst"))
            LET.SubElement(st, _qn(PML_NS, "cond"), {"delay": str(row_delay_ms)})
            children = LET.SubElement(row, _qn(PML_NS, "childTnLst"))

            if cue.kind == "fade_in":
                make_visibility_set(children, cue.shape_id, "visible")
                ae = LET.SubElement(children, _qn(PML_NS, "animEffect"), {"transition": "in", "filter": "fade"})
                bhvr = LET.SubElement(ae, _qn(PML_NS, "cBhvr"))
                LET.SubElement(bhvr, _qn(PML_NS, "cTn"), {"id": str(alloc_id()), "dur": str(cue.duration_ms)})
                make_sp_tgt(bhvr, cue.shape_id)

            elif cue.kind == "wipe":
                _, filt = _WIPE_SUBTYPES[cue.params["direction"]]
                make_visibility_set(children, cue.shape_id, "visible")
                ae = LET.SubElement(children, _qn(PML_NS, "animEffect"), {"transition": "in", "filter": filt})
                bhvr = LET.SubElement(ae, _qn(PML_NS, "cBhvr"))
                LET.SubElement(bhvr, _qn(PML_NS, "cTn"), {"id": str(alloc_id()), "dur": str(cue.duration_ms)})
                make_sp_tgt(bhvr, cue.shape_id)

            elif cue.kind == "scale_in":
                make_visibility_set(children, cue.shape_id, "visible")
                sr = float(cue.params.get("start_ratio", 0.85))
                for attr_name, expr in (("ppt_w", f"{sr:g}*#ppt_w"), ("ppt_h", f"{sr:g}*#ppt_h")):
                    anim = LET.SubElement(children, _qn(PML_NS, "anim"), {"calcmode": "lin", "valueType": "num"})
                    bhvr = LET.SubElement(anim, _qn(PML_NS, "cBhvr"))
                    ctn_attrs = {"id": str(alloc_id()), "dur": str(cue.duration_ms), "fill": "hold"}
                    if bounce_v:
                        ctn_attrs[_qn(P14_NS, "bounceEnd")] = str(int(round(float(bounce_v) * 100000)))
                    LET.SubElement(bhvr, _qn(PML_NS, "cTn"), ctn_attrs)
                    make_sp_tgt(bhvr, cue.shape_id)
                    al = LET.SubElement(bhvr, _qn(PML_NS, "attrNameLst"))
                    LET.SubElement(al, _qn(PML_NS, "attrName")).text = attr_name
                    tav_lst = LET.SubElement(anim, _qn(PML_NS, "tavLst"))
                    tav0 = LET.SubElement(tav_lst, _qn(PML_NS, "tav"), {"tm": "0"})
                    val0 = LET.SubElement(tav0, _qn(PML_NS, "val"))
                    LET.SubElement(val0, _qn(PML_NS, "strVal"), {"val": expr})
                    tav1 = LET.SubElement(tav_lst, _qn(PML_NS, "tav"), {"tm": "100000"})
                    val1 = LET.SubElement(tav1, _qn(PML_NS, "val"))
                    LET.SubElement(val1, _qn(PML_NS, "strVal"), {"val": f"#{attr_name}"})

            elif cue.kind == "motion_path":
                dx = float(cue.params.get("dx", 0.0))
                dy = float(cue.params.get("dy", 0.05))
                path_str = f"M {dx:g} {dy:g} L 0 0 E"
                am = LET.SubElement(
                    children,
                    _qn(PML_NS, "animMotion"),
                    {"origin": "layout", "path": path_str, "pathEditMode": "relative", "ptsTypes": ""},
                )
                bhvr = LET.SubElement(am, _qn(PML_NS, "cBhvr"))
                LET.SubElement(bhvr, _qn(PML_NS, "cTn"), {"id": str(alloc_id()), "dur": str(cue.duration_ms), "fill": "hold"})
                make_sp_tgt(bhvr, cue.shape_id)
                al = LET.SubElement(bhvr, _qn(PML_NS, "attrNameLst"))
                LET.SubElement(al, _qn(PML_NS, "attrName")).text = "ppt_x"
                LET.SubElement(al, _qn(PML_NS, "attrName")).text = "ppt_y"

            elif cue.kind == "spin":
                deg = float(cue.params.get("degrees", 360.0))
                by_val = str(int(round(deg * 60000)))
                ar = LET.SubElement(children, _qn(PML_NS, "animRot"), {"by": by_val})
                bhvr = LET.SubElement(ar, _qn(PML_NS, "cBhvr"))
                LET.SubElement(bhvr, _qn(PML_NS, "cTn"), {"id": str(alloc_id()), "dur": str(cue.duration_ms), "fill": "hold"})
                make_sp_tgt(bhvr, cue.shape_id)
                al = LET.SubElement(bhvr, _qn(PML_NS, "attrNameLst"))
                LET.SubElement(al, _qn(PML_NS, "attrName")).text = "r"

            elif cue.kind == "grow_shrink":
                sc = int(round(float(cue.params.get("scale", 1.08)) * 100000))
                asc = LET.SubElement(children, _qn(PML_NS, "animScale"))
                bhvr = LET.SubElement(asc, _qn(PML_NS, "cBhvr"))
                LET.SubElement(bhvr, _qn(PML_NS, "cTn"), {"id": str(alloc_id()), "dur": str(cue.duration_ms), "fill": "hold"})
                make_sp_tgt(bhvr, cue.shape_id)
                LET.SubElement(asc, _qn(PML_NS, "by"), {"x": str(sc), "y": str(sc)})

            elif cue.kind == "exit_fade":
                ae = LET.SubElement(children, _qn(PML_NS, "animEffect"), {"transition": "out", "filter": "fade"})
                bhvr = LET.SubElement(ae, _qn(PML_NS, "cBhvr"))
                LET.SubElement(bhvr, _qn(PML_NS, "cTn"), {"id": str(alloc_id()), "dur": str(cue.duration_ms)})
                make_sp_tgt(bhvr, cue.shape_id)
                make_visibility_set(children, cue.shape_id, "hidden", set_delay=max(0, cue.duration_ms - 1))

            return row

        timing = LET.Element(_qn(PML_NS, "timing"), nsmap={"p": PML_NS, **({"p14": P14_NS} if uses_p14_bounce else {})})
        tn_lst = LET.SubElement(timing, _qn(PML_NS, "tnLst"))
        root_par = LET.SubElement(tn_lst, _qn(PML_NS, "par"))
        root_ctn = LET.SubElement(
            root_par,
            _qn(PML_NS, "cTn"),
            {"id": "1", "dur": "indefinite", "restart": "never", "nodeType": "tmRoot"},
        )
        root_children = LET.SubElement(root_ctn, _qn(PML_NS, "childTnLst"))

        seq = LET.SubElement(root_children, _qn(PML_NS, "seq"), {"concurrent": "1", "nextAc": "seek"})
        seq_ctn = LET.SubElement(seq, _qn(PML_NS, "cTn"), {"id": "2", "dur": "indefinite", "nodeType": "mainSeq"})
        seq_children = LET.SubElement(seq_ctn, _qn(PML_NS, "childTnLst"))

        for g_idx, grp in enumerate(groups):
            grp_par = LET.SubElement(seq_children, _qn(PML_NS, "par"))
            grp_ctn = LET.SubElement(grp_par, _qn(PML_NS, "cTn"), {"id": str(alloc_id()), "fill": "hold"})
            grp_st = LET.SubElement(grp_ctn, _qn(PML_NS, "stCondLst"))
            LET.SubElement(grp_st, _qn(PML_NS, "cond"), {"delay": "indefinite"})
            first_trig = grp[0][0].trigger
            if g_idx == 0 and first_trig != "on_click":
                c2 = LET.SubElement(grp_st, _qn(PML_NS, "cond"), {"evt": "onBegin", "delay": "0"})
                LET.SubElement(c2, _qn(PML_NS, "tn"), {"val": "2"})
            grp_children = LET.SubElement(grp_ctn, _qn(PML_NS, "childTnLst"))

            for cue, offset_ms in grp:
                wrap_par = LET.SubElement(grp_children, _qn(PML_NS, "par"))
                wrap_ctn = LET.SubElement(wrap_par, _qn(PML_NS, "cTn"), {"id": str(alloc_id()), "fill": "hold"})
                wrap_st = LET.SubElement(wrap_ctn, _qn(PML_NS, "stCondLst"))
                LET.SubElement(wrap_st, _qn(PML_NS, "cond"), {"delay": str(offset_ms)})
                wrap_children = LET.SubElement(wrap_ctn, _qn(PML_NS, "childTnLst"))
                inner_par = LET.SubElement(wrap_children, _qn(PML_NS, "par"))
                nt = (
                    "clickEffect"
                    if cue.trigger == "on_click"
                    else ("withEffect" if cue.trigger == "with_previous" else "afterEffect")
                )
                inner_par.append(build_row(cue, nt, 0))

        prev_lst = LET.SubElement(seq, _qn(PML_NS, "prevCondLst"))
        prev_cond = LET.SubElement(prev_lst, _qn(PML_NS, "cond"), {"evt": "onPrev", "delay": "0"})
        LET.SubElement(LET.SubElement(prev_cond, _qn(PML_NS, "tgtEl")), _qn(PML_NS, "sldTgt"))

        next_lst = LET.SubElement(seq, _qn(PML_NS, "nextCondLst"))
        next_cond = LET.SubElement(next_lst, _qn(PML_NS, "cond"), {"evt": "onNext", "delay": "0"})
        LET.SubElement(LET.SubElement(next_cond, _qn(PML_NS, "tgtEl")), _qn(PML_NS, "sldTgt"))

        if uses_p14_bounce:
            import copy

            fb_timing = copy.deepcopy(timing)
            for node in fb_timing.iter():
                node.attrib.pop(_qn(P14_NS, "presetBounceEnd"), None)
                node.attrib.pop(_qn(P14_NS, "bounceEnd"), None)
            ac_timing = LET.Element(_qn(MC_NS, "AlternateContent"), nsmap={"mc": MC_NS, "p14": P14_NS})
            ch = LET.SubElement(ac_timing, _qn(MC_NS, "Choice"), {"Requires": "p14"})
            ch.append(timing)
            fb = LET.SubElement(ac_timing, _qn(MC_NS, "Fallback"))
            fb.append(fb_timing)
            insert_node = ac_timing
        else:
            insert_node = timing

        ext_lst = sld.find(_qn(PML_NS, "extLst"))
        if ext_lst is not None:
            sld.insert(list(sld).index(ext_lst), insert_node)
        else:
            sld.append(insert_node)


def make_letter_cutout_png(
    bg_path: str,
    mask_path: str,
    out_path: str,
    width_px: int = 1376,
    height_px: int = 768,
    scale: float = 0.90,
    x_shift_px: int = 0,
    y_shift_px: int = 0,
) -> str:
    """
    Create a stationary RGBA PNG containing ONLY background-textured letterforms
    (alpha=255 inside white mask strokes, alpha=0 outside), pixel-aligned to bg_path.
    """
    import numpy as np
    from PIL import Image

    bg = Image.open(bg_path).convert("RGB").resize((width_px, height_px), Image.LANCZOS)
    m = Image.open(mask_path).convert("L").resize((width_px, height_px), Image.LANCZOS)

    if scale != 1.0 or x_shift_px != 0 or y_shift_px != 0:
        nw, nh = int(round(width_px * scale)), int(round(height_px * scale))
        m_scaled = m.resize((nw, nh), Image.LANCZOS)
        canvas = Image.new("L", (width_px, height_px), 0)
        ox = (width_px - nw) // 2 + x_shift_px
        oy = (height_px - nh) // 2 + y_shift_px
        canvas.paste(m_scaled, (ox, oy))
        m = canvas

    m_arr = np.array(m, dtype=np.float32)
    alpha = np.round(np.clip((m_arr - 28.0) / (190.0 - 28.0), 0.0, 1.0) * 255.0).astype(np.uint8)
    rgba = np.dstack([np.array(bg, dtype=np.uint8), alpha])
    Image.fromarray(rgba, mode="RGBA").save(out_path)
    return out_path


def add_curtain_reveal_pair(
    slide_open,
    slide_closed,
    bg_path: str,
    letter_cutout_png: str,
    slide_w_in: float = 13.333,
    slide_h_in: float = 7.5,
    morph_duration_s: float = 1.75,
    curtain_rgb=None,
    name_prefix: str = "reveal",
) -> None:
    """
    Build the 3-layer Track-Matte closing sequence across two slides:
      1. Bottom: stationary 100% background
      2. Middle: top/bottom solid curtains closing 100% seamlessly to y = H/2 via Morph
      3. Top:    stationary pixel-aligned cutout letters emerging in place
    """
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches

    c_rgb = curtain_rgb or RGBColor(0x06, 0x07, 0x09)
    half_h = slide_h_in / 2.0

    def _add_rect(sld, nm, left, top, w, h):
        shp = sld.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(w), Inches(h))
        shp.name = nm
        shp.fill.solid()
        shp.fill.fore_color.rgb = c_rgb
        shp.line.fill.background()
        return shp

    # Open slide (pre-staged curtains outside frame)
    b1 = slide_open.shapes.add_picture(bg_path, Inches(0.0), Inches(0.0), width=Inches(slide_w_in), height=Inches(slide_h_in))
    b1.name = f"!!{name_prefix}_bg"
    _add_rect(slide_open, f"!!{name_prefix}_curtain_top", 0.0, -half_h, slide_w_in, half_h)
    _add_rect(slide_open, f"!!{name_prefix}_curtain_bottom", 0.0, slide_h_in, slide_w_in, half_h)
    l1 = slide_open.shapes.add_picture(letter_cutout_png, Inches(0.0), Inches(0.0), width=Inches(slide_w_in), height=Inches(slide_h_in))
    l1.name = f"!!{name_prefix}_letters"

    # Closed slide (curtains meet 100% seamlessly at center)
    enable_morph(slide_closed, duration_s=morph_duration_s, option="byObject")
    b2 = slide_closed.shapes.add_picture(bg_path, Inches(0.0), Inches(0.0), width=Inches(slide_w_in), height=Inches(slide_h_in))
    b2.name = f"!!{name_prefix}_bg"
    _add_rect(slide_closed, f"!!{name_prefix}_curtain_top", 0.0, 0.0, slide_w_in, half_h + 0.01)
    _add_rect(slide_closed, f"!!{name_prefix}_curtain_bottom", 0.0, half_h - 0.01, slide_w_in, half_h + 0.01)
    l2 = slide_closed.shapes.add_picture(letter_cutout_png, Inches(0.0), Inches(0.0), width=Inches(slide_w_in), height=Inches(slide_h_in))
    l2.name = f"!!{name_prefix}_letters"
