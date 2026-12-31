#!/usr/bin/env python3
"""Generate Swiss-editorial 3D isometric bird's-eye venue guide posters for JBC:
  1. assets/12-jbc-spectator-venue-guide.png  (Visitor / Team / Leader Wayfinding Map)
  2. assets/13-jbc-ops-flow-birdseye.png      (Committee Backstage Operations & Dispatch Map)
Uses true mathematical 3D isometric SVG projection + Headless Chrome 2x Retina rendering.
"""
import os, math, html, subprocess

ROOT = "/Users/fredchan/Sites/JBC-event-organizer"
OUT_12 = os.path.join(ROOT, "assets", "12-jbc-spectator-venue-guide.png")
OUT_13 = os.path.join(ROOT, "assets", "13-jbc-ops-flow-birdseye.png")
SCRATCH = "/Users/fredchan/.t3/userdata/providers/antigravity/ac0a3dfd6dddb20962cecff6ee5fe65e19d3923be20e52c5ab52ff877f7e4c32/antigravity-acp/brain/2faed639-1d18-4f0e-acb3-dc06ddfe86ce/scratch"
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

# Isometric Projection Helper
# Arena coordinate system:
#   u in [0..100] (left-to-right width across venue)
#   v in [0..82]  (back-to-front depth: v=0 is back/high-level row, v=82 is front lobby/entrance)
#   z >= 0        (vertical height upward)
COS30 = 0.8660254
SIN30 = 0.50

def make_iso(origin_x=420.0, origin_y=92.0, scale=4.15):
    def p(u, v, z=0.0):
        sx = origin_x + (u - v) * COS30 * scale
        sy = origin_y + (u + v) * SIN30 * scale - z * scale
        return (round(sx, 1), round(sy, 1))
    return p

def pts(coords):
    return " ".join(f"{x},{y}" for x, y in coords)

def iso_poly(p, u1, v1, u2, v2, z=0.0, fill="#fff", stroke="none", sw=1, opacity=1.0, extra=""):
    c = [p(u1, v1, z), p(u2, v1, z), p(u2, v2, z), p(u1, v2, z)]
    return f'<polygon points="{pts(c)}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}" opacity="{opacity}" {extra}/>'

def iso_box(p, u1, v1, u2, v2, z1, z2, top_c, right_c, left_c, stroke="rgba(15,23,42,0.12)", sw=0.7):
    # Top face (z2), front-right face (u2), front-left face (v2)
    top = [p(u1, v1, z2), p(u2, v1, z2), p(u2, v2, z2), p(u1, v2, z2)]
    fr  = [p(u2, v1, z2), p(u2, v2, z2), p(u2, v2, z1), p(u2, v1, z1)]
    fl  = [p(u1, v2, z2), p(u2, v2, z2), p(u2, v2, z1), p(u1, v2, z1)]
    return (
        f'<polygon points="{pts(fl)}" fill="{left_c}" stroke="{stroke}" stroke-width="{sw}"/>'
        f'<polygon points="{pts(fr)}" fill="{right_c}" stroke="{stroke}" stroke-width="{sw}"/>'
        f'<polygon points="{pts(top)}" fill="{top_c}" stroke="{stroke}" stroke-width="{sw}"/>'
    )

def iso_back_walls(p, u_max=100, v_max=82, wall_h=11, wall_t=2.2):
    # Outer shadow base
    out = []
    # Soft ambient drop shadow
    out.append(iso_poly(p, -2, -2, u_max+2.5, v_max+2.5, -1.6, fill="#CBD5E1", opacity=0.45))
    # Slab thickness
    out.append(iso_box(p, 0, 0, u_max, v_max, -1.5, 0, "#F8FAFC", "#CBD5E1", "#DCE3EC", stroke="#CBD5E1", sw=0.8))
    # Back-left wall (v = 0..wall_t)
    out.append(iso_box(p, -wall_t, -wall_t, u_max, 0, 0, wall_h, "#E2E8F0", "#CBD5E1", "#D5DCE6", stroke="#94A3B8", sw=0.5))
    # Back-right wall? No, back-left is u=0 (facing +u) and back-top is v=0 (facing +v)
    out.append(iso_box(p, -wall_t, 0, 0, v_max, 0, wall_h, "#E2E8F0", "#CBD5E1", "#BAC5D4", stroke="#94A3B8", sw=0.5))
    # Subtle structural floor grid lines
    for u in range(10, u_max, 10):
        x1, y1 = p(u, 0, 0.02); x2, y2 = p(u, v_max, 0.02)
        out.append(f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="#E2E8F0" stroke-width="0.6"/>')
    for v in range(10, v_max, 10):
        x1, y1 = p(0, v, 0.02); x2, y2 = p(u_max, v, 0.02)
        out.append(f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="#E2E8F0" stroke-width="0.6"/>')
    return "\n".join(out)

def iso_mats_cluster(p, u1, v1, cols, rows, mw, mh, gap_u, gap_v, fill, border, stool=True):
    out = []
    for r in range(rows):
        for c in range(cols):
            cu = u1 + c * (mw + gap_u)
            cv = v1 + r * (mh + gap_v)
            out.append(iso_poly(p, cu, cv, cu+mw, cv+mh, 0.15, fill=fill, stroke=border, sw=0.85))
            # inner white map detail
            out.append(iso_poly(p, cu+0.55, cv+0.55, cu+mw-0.55, cv+mh-0.55, 0.18, fill="#FFFFFF", opacity=0.72))
    # tiny referee red stools in cross centers
    if stool and cols >= 2 and rows >= 2:
        for r in range(0, rows-1, 2):
            for c in range(0, cols-1, 2):
                su = u1 + (c+1)*mw + c*gap_u + gap_u/2 - 0.5
                sv = v1 + (r+1)*mh + r*gap_v + gap_v/2 - 0.5
                out.append(iso_box(p, su, sv, su+1.0, sv+1.0, 0.15, 1.35, "#EF4444", "#B91C1C", "#DC2626", sw=0.3))
    return "\n".join(out)

def iso_pillar(p, u, v, color_top, color_r, color_l, h=7.5):
    return iso_box(p, u, v, u+1.9, v+1.9, 0.1, h, color_top, color_r, color_l, stroke="rgba(255,255,255,0.45)", sw=0.45)

def iso_route(p, waypoints, color, width=3.2, dashed=False, marker_id=""):
    d_pts = [p(u, v, 0.35) for u, v in waypoints]
    d = "M " + " L ".join(f"{x},{y}" for x, y in d_pts)
    dash = 'stroke-dasharray="7 5"' if dashed else ""
    mk = f'marker-end="url(#{marker_id})"' if marker_id else ""
    return (
        f'<path d="{d}" fill="none" stroke="rgba(255,255,255,0.85)" stroke-width="{width+2.4}" stroke-linecap="round" stroke-linejoin="round" {dash}/>'
        f'<path d="{d}" fill="none" stroke="{color}" stroke-width="{width}" stroke-linecap="round" stroke-linejoin="round" {dash} {mk}/>'
    )

def iso_pin(p, u, v, z, code, color, label=None, dx=0, dy=-26, pill_side="right"):
    bx, by = p(u, v, z)
    tx, ty = bx + dx, by + dy
    out = [
        f'<line x1="{bx}" y1="{by}" x2="{tx}" y2="{ty}" stroke="{color}" stroke-width="1.6" stroke-dasharray="2.5 2"/>',
        f'<circle cx="{bx}" cy="{by}" r="3.2" fill="{color}" stroke="#FFFFFF" stroke-width="1.4"/>',
        f'<circle cx="{tx}" cy="{ty}" r="12.5" fill="{color}" stroke="#FFFFFF" stroke-width="2.2" filter="url(#pinShadow)"/>',
        f'<text x="{tx}" y="{ty+3.8}" text-anchor="middle" fill="#FFFFFF" font-size="9.5" font-weight="800" font-family="PingFang SC, sans-serif">{html.escape(code)}</text>',
    ]
    if label:
        lw = len(label) * 9.5 + 16
        lx = tx + 16 if pill_side == "right" else tx - 16 - lw
        out.append(f'<rect x="{lx}" y="{ty-10.5}" width="{lw}" height="21" rx="5" fill="#FFFFFF" stroke="{color}" stroke-width="1.2" filter="url(#pinShadow)"/>')
        out.append(f'<text x="{lx + lw/2}" y="{ty+3.5}" text-anchor="middle" fill="#0F172A" font-size="9.8" font-weight="700" font-family="PingFang SC, sans-serif">{html.escape(label)}</text>')
    return "\n".join(out)

def iso_tag_banner(p, u, v, z, title, sub="", bg="#0F2942", fg="#FFFFFF", sub_fg="#E2E8F0", w=116):
    x, y = p(u, v, z)
    h = 30 if sub else 22
    rx = x - w/2
    ry = y - h/2
    out = [
        f'<rect x="{rx}" y="{ry}" width="{w}" height="{h}" rx="5" fill="{bg}" filter="url(#pinShadow)"/>',
        f'<text x="{x}" y="{ry + (12.5 if sub else 14.5)}" text-anchor="middle" fill="{fg}" font-size="9.8" font-weight="800" font-family="PingFang SC, sans-serif">{html.escape(title)}</text>',
    ]
    if sub:
        out.append(f'<text x="{x}" y="{ry + 24}" text-anchor="middle" fill="{sub_fg}" font-size="7.8" font-weight="600" font-family="PingFang SC, sans-serif">{html.escape(sub)}</text>')
    return "\n".join(out)

def iso_station_badge(p, u, v, z, code, color, title, sub="", dx=0, dy=-28, align="center"):
    """Unified floating station pill (circular badge + label) with clean leader stem — ZERO pin/banner collisions!"""
    bx, by = p(u, v, z)
    tx, ty = bx + dx, by + dy
    text_w = max(len(title) * 9.6, len(sub) * 7.6) + 18
    h = 30 if sub else 23
    pill_w = 24 + text_w
    if align == "left":
        rx = tx - pill_w + 13
    elif align == "right":
        rx = tx - 13
    else:
        rx = tx - pill_w / 2
    ry = ty - h / 2
    cx = rx + 13
    cy = ty
    tx_lbl = rx + 26
    out = [
        f'<line x1="{bx}" y1="{by}" x2="{tx}" y2="{ty}" stroke="{color}" stroke-width="1.6" stroke-dasharray="3 2"/>',
        f'<circle cx="{bx}" cy="{by}" r="3.2" fill="{color}" stroke="#FFFFFF" stroke-width="1.4"/>',
        f'<rect x="{rx}" y="{ry}" width="{pill_w}" height="{h}" rx="6" fill="#FFFFFF" stroke="{color}" stroke-width="1.4" filter="url(#pinShadow)"/>',
        f'<circle cx="{cx}" cy="{cy}" r="10.5" fill="{color}"/>',
        f'<text x="{cx}" y="{cy+3.5}" text-anchor="middle" fill="#FFFFFF" font-size="8.6" font-weight="900" font-family="PingFang SC, sans-serif">{html.escape(code)}</text>',
        f'<text x="{tx_lbl}" y="{ry + (12.5 if sub else 15)}" text-anchor="start" fill="#0F172A" font-size="9.6" font-weight="800" font-family="PingFang SC, sans-serif">{html.escape(title)}</text>',
    ]
    if sub:
        out.append(f'<text x="{tx_lbl}" y="{ry + 23.5}" text-anchor="start" fill="#64748B" font-size="7.6" font-weight="600" font-family="PingFang SC, sans-serif">{html.escape(sub)}</text>')
    return "\n".join(out)


def build_venue_base_svg(mode="spectator"):
    p = make_iso(origin_x=408.0, origin_y=76.0, scale=4.55)
    svg = []
    svg.append("""
    <defs>
      <filter id="pinShadow" x="-20%" y="-20%" width="140%" height="140%">
        <feDropShadow dx="0" dy="2" stdDeviation="2.2" flood-color="#0F172A" flood-opacity="0.18"/>
      </filter>
      <pattern id="noEntryHatch" width="8" height="8" patternUnits="userSpaceOnUse" patternTransform="rotate(45)">
        <line x1="0" y1="0" x2="0" y2="8" stroke="#64748B" stroke-width="2" stroke-opacity="0.22"/>
      </pattern>
      <marker id="arrAmber" viewBox="0 0 10 10" refX="7" refY="5" markerWidth="5.5" markerHeight="5.5" orient="auto-start-reverse">
        <path d="M 0 1 L 10 5 L 0 9 z" fill="#F59E0B"/>
      </marker>
      <marker id="arrBlue" viewBox="0 0 10 10" refX="7" refY="5" markerWidth="5.5" markerHeight="5.5" orient="auto-start-reverse">
        <path d="M 0 1 L 10 5 L 0 9 z" fill="#2563EB"/>
      </marker>
      <marker id="arrRed" viewBox="0 0 10 10" refX="7" refY="5" markerWidth="5.5" markerHeight="5.5" orient="auto-start-reverse">
        <path d="M 0 1 L 10 5 L 0 9 z" fill="#DC2626"/>
      </marker>
      <marker id="arrGreen" viewBox="0 0 10 10" refX="7" refY="5" markerWidth="5.5" markerHeight="5.5" orient="auto-start-reverse">
        <path d="M 0 1 L 10 5 L 0 9 z" fill="#059669"/>
      </marker>
      <marker id="arrPurple" viewBox="0 0 10 10" refX="7" refY="5" markerWidth="5.5" markerHeight="5.5" orient="auto-start-reverse">
        <path d="M 0 1 L 10 5 L 0 9 z" fill="#7C3AED"/>
      </marker>
    </defs>
    """)

    # 1. Floor slab & architectural back walls
    svg.append(iso_back_walls(p, u_max=100, v_max=82, wall_h=10.5, wall_t=2.0))

    # 2. Functional Floor Zoning Pads (v=0..58 is Inside Arena / Restricted to Teams & Refs; v=58..82 is Front Public Lobby)
    # Restricted arena subtle floor tint + hatch
    svg.append(iso_poly(p, 2, 2, 92, 57, 0.05, fill="#EFF6FF", opacity=0.45))
    svg.append(iso_poly(p, 2, 2, 92, 57, 0.07, fill="url(#noEntryHatch)"))
    # Staff Express Lane along right wall (u=93..99)
    svg.append(iso_poly(p, 93, 2, 99, 78, 0.08, fill="#F3E8FF", stroke="#C4B5FD", sw=0.8))
    # Central Main Aisle (u=44..50, v=2..57)
    svg.append(iso_poly(p, 44.5, 2, 50.5, 57, 0.09, fill="#E0F2FE", stroke="#93C5FD", sw=0.7))

    # 3. Four-Tier Challenge Mats (Back v=3..17 High Levels -> Front v=44..54 Low Levels)
    # Tier 4 (Back, v=4..16): Left=新秀级 X (Purple), Right=进阶级 J (Orange) + 高手级 G (Crimson)
    svg.append(iso_mats_cluster(p, 5, 4, cols=6, rows=2, mw=4.8, mh=4.5, gap_u=1.3, gap_v=1.6, fill="#8B5CF6", border="#6D28D9"))
    svg.append(iso_mats_cluster(p, 53, 4, cols=3, rows=2, mw=4.8, mh=4.5, gap_u=1.3, gap_v=1.6, fill="#F59E0B", border="#B45309"))
    svg.append(iso_mats_cluster(p, 73, 4, cols=3, rows=2, mw=4.8, mh=4.5, gap_u=1.3, gap_v=1.6, fill="#E11D48", border="#9F1239"))

    # Charging Strip 2 (v=17..19.2)
    svg.append(iso_box(p, 5, 17.2, 42, 18.8, 0.1, 0.9, "#FACC15", "#CA8A04", "#EAB308", sw=0.4))
    svg.append(iso_box(p, 53, 17.2, 90, 18.8, 0.1, 0.9, "#FACC15", "#CA8A04", "#EAB308", sw=0.4))

    # Tier 3 (v=20.5..31): Left=入门级 A (Coral), Right=入门级 B (Red-Orange)
    svg.append(iso_mats_cluster(p, 5, 20.5, cols=6, rows=2, mw=4.8, mh=4.2, gap_u=1.3, gap_v=1.5, fill="#FB7185", border="#E11D48"))
    svg.append(iso_mats_cluster(p, 53, 20.5, cols=6, rows=2, mw=4.8, mh=4.2, gap_u=1.3, gap_v=1.5, fill="#EF4444", border="#B91C1C"))

    # Charging Strip 1 (v=32..33.6)
    svg.append(iso_box(p, 5, 31.8, 42, 33.4, 0.1, 0.9, "#FACC15", "#CA8A04", "#EAB308", sw=0.4))
    svg.append(iso_box(p, 53, 31.8, 90, 33.4, 0.1, 0.9, "#FACC15", "#CA8A04", "#EAB308", sw=0.4))

    # Tier 2 (v=35..45): Left=探索级 B (Sky Blue), Right=探索级 A (Royal Blue)
    svg.append(iso_mats_cluster(p, 5, 35, cols=6, rows=2, mw=4.8, mh=4.0, gap_u=1.3, gap_v=1.4, fill="#38BDF8", border="#0284C7"))
    svg.append(iso_mats_cluster(p, 53, 35, cols=6, rows=2, mw=4.8, mh=4.0, gap_u=1.3, gap_v=1.4, fill="#2563EB", border="#1D4ED8"))

    # Tier 1 (v=46.5..55.5): Left=启蒙级 A (Emerald), Right=启蒙级 B + C (Teal & Green)
    svg.append(iso_mats_cluster(p, 5, 46.5, cols=6, rows=2, mw=4.8, mh=3.6, gap_u=1.3, gap_v=1.3, fill="#10B981", border="#047857"))
    svg.append(iso_mats_cluster(p, 53, 46.5, cols=3, rows=2, mw=4.8, mh=3.6, gap_u=1.3, gap_v=1.3, fill="#14B8A6", border="#0F766E"))
    svg.append(iso_mats_cluster(p, 73, 46.5, cols=3, rows=2, mw=4.8, mh=3.6, gap_u=1.3, gap_v=1.3, fill="#22C55E", border="#15803D"))

    # 4. Iconic 4-Sided Colored Zone Pillars inside arena (matching real photos!)
    svg.append(iso_pillar(p, 42.3, 47.0, "#34D399", "#059669", "#10B981", h=7.2))  # 启蒙A
    svg.append(iso_pillar(p, 50.8, 47.0, "#4ADE80", "#16A34A", "#22C55E", h=7.2))  # 启蒙B/C
    svg.append(iso_pillar(p, 42.3, 36.0, "#60A5FA", "#1D4ED8", "#2563EB", h=7.2))  # 探索B
    svg.append(iso_pillar(p, 50.8, 36.0, "#3B82F6", "#1E40AF", "#1D4ED8", h=7.2))  # 探索A
    svg.append(iso_pillar(p, 42.3, 21.5, "#FB7185", "#BE123C", "#E11D48", h=7.2))  # 入门A
    svg.append(iso_pillar(p, 50.8, 21.5, "#F87171", "#B91C1C", "#DC2626", h=7.2))  # 入门B
    svg.append(iso_pillar(p, 42.3, 6.0,  "#A78BFA", "#5B21B6", "#7C3AED", h=7.5))  # 新秀X
    svg.append(iso_pillar(p, 50.8, 6.0,  "#FBBF24", "#B45309", "#D97706", h=7.5))  # 进阶J

    # Academic supply table in center aisle
    svg.append(iso_box(p, 46.2, 27.5, 49.0, 32.5, 0.1, 2.2, "#FFFFFF", "#CBD5E1", "#E2E8F0", stroke="#64748B", sw=0.6))

    # 5. Double-Layer Hard Barrier (Blue Botball Fences) at v=57.2 with Concave Gate Opening (u=42..53)
    svg.append(iso_box(p, 2, 57.0, 41, 58.3, 0.1, 3.0, "#3B82F6", "#1D4ED8", "#2563EB", stroke="#1E3A8A", sw=0.5))
    svg.append(iso_box(p, 54, 57.0, 92, 58.3, 0.1, 3.0, "#3B82F6", "#1D4ED8", "#2563EB", stroke="#1E3A8A", sw=0.5))
    # Concave U-shaped entrance gate fences (u=41..54, v=57..62)
    svg.append(iso_box(p, 40.5, 57.0, 41.6, 62.5, 0.1, 2.8, "#60A5FA", "#1D4ED8", "#2563EB"))
    svg.append(iso_box(p, 53.4, 57.0, 54.5, 62.5, 0.1, 2.8, "#60A5FA", "#1D4ED8", "#2563EB"))

    # Maintenance Zones (维修区 A/B & C/D) tucked just inside barriers
    svg.append(iso_box(p, 4, 54.2, 16, 56.8, 0.1, 1.8, "#FEF3C7", "#D97706", "#F59E0B", stroke="#B45309", sw=0.5))
    svg.append(iso_pillar(p, 2.2, 54.2, "#EF4444", "#B91C1C", "#DC2626", h=7.2))  # 维修区立柱
    svg.append(iso_box(p, 78, 54.2, 90, 56.8, 0.1, 1.8, "#FEF3C7", "#D97706", "#F59E0B", stroke="#B45309", sw=0.5))

    # 6. Front Public Zone (v=60..81):
    # Left (u=3..24, v=61..77): Award Queue Zone (5 color-coded award pillars + parallel stanchions + tables!)
    svg.append(iso_poly(p, 3, 61, 26, 78, 0.08, fill="#FFFBEB", stroke="#FCD34D", sw=0.8))
    award_colors = [
        ("#EF4444", "#B91C1C", "#DC2626"),  # 金奖
        ("#FACC15", "#CA8A04", "#EAB308"),  # 一等(低龄)
        ("#FDE047", "#CA8A04", "#EAB308"),  # 一等(高龄)
        ("#94A3B8", "#475569", "#64748B"),  # 二等
        ("#FB923C", "#C2410C", "#EA580C"),  # 三等
    ]
    for idx, (ct, cr, cl) in enumerate(award_colors):
        pu = 5.0 + idx * 3.9
        svg.append(iso_pillar(p, pu, 62.5, ct, cr, cl, h=6.4))
        # stanchion lane line forward
        x1, y1 = p(pu+0.9, 64.6, 1.2); x2, y2 = p(pu+0.9, 75.5, 1.2)
        svg.append(f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="#1E293B" stroke-width="1.3"/>')
    # Award tables behind pillars
    svg.append(iso_box(p, 4.5, 60.0, 23.5, 62.0, 0.1, 2.0, "#1E3A8A", "#0F172A", "#1E293B"))

    # Center-Front (u=28..52, v=64..72): Main Stage & Giant LED Screen (or placed at left-back / front-center)
    # Wait: in our real layout, Main Stage sits centered at front public zone (u=28..40, v=61..66) or front-right?
    # Let's place Main Stage prominently at u=27..40, v=60..66 with angled LED backdrop!
    svg.append(iso_box(p, 27.5, 60.5, 39.5, 67.5, 0.1, 2.2, "#1E3A8A", "#0F172A", "#172554", stroke="#3B82F6", sw=0.6))
    svg.append(iso_box(p, 28.0, 60.0, 39.0, 61.0, 2.2, 8.8, "#0F172A", "#1E3A8A", "#2563EB", stroke="#60A5FA", sw=0.7))

    # Front Lobby Right-Center (u=56..74, v=62..72): Leader Lounge (领队休息区)
    svg.append(iso_poly(p, 56, 61, 74, 72, 0.1, fill="#F1F5F9", stroke="#94A3B8", sw=0.8))
    for rx in range(3):
        svg.append(iso_box(p, 58 + rx*5.0, 63.5, 61.5 + rx*5.0, 66.0, 0.1, 1.5, "#FFFFFF", "#CBD5E1", "#E2E8F0"))
        svg.append(iso_box(p, 58 + rx*5.0, 68.0, 61.5 + rx*5.0, 70.5, 0.1, 1.5, "#FFFFFF", "#CBD5E1", "#E2E8F0"))

    # Far Right Public Zone (u=76..91, v=61..70): Independent Scoring Hub (独立成统区)
    svg.append(iso_poly(p, 76, 60.5, 91, 70.5, 0.1, fill="#FEF3C7", stroke="#F59E0B", sw=0.9))
    svg.append(iso_box(p, 78, 62.5, 89, 65.0, 0.1, 1.8, "#FFFFFF", "#CBD5E1", "#E2E8F0"))
    svg.append(iso_box(p, 78, 66.5, 89, 69.0, 0.1, 1.8, "#FFFFFF", "#CBD5E1", "#E2E8F0"))

    # Front-Most Lobby (v=73..81): Info Desk / Check-in / Photo Wall / Entrance Arch
    # Check-in & Info Desk (u=60..80, v=74..79)
    svg.append(iso_box(p, 62, 74.5, 78, 78.2, 0.1, 2.5, "#0F2942", "#091A2B", "#1E3A5F", stroke="#38BDF8", sw=0.6))
    # Photo Wall (u=29..39, v=75..78)
    svg.append(iso_box(p, 29, 75.5, 38.5, 76.7, 0.1, 6.2, "#E11D48", "#9F1239", "#BE123C", stroke="#FDA4AF", sw=0.6))
    # Academic Storage Room (back-right corner u=93..99, v=3..16)
    svg.append(iso_box(p, 93.5, 3.0, 98.8, 15.0, 0.1, 4.5, "#EDE9FE", "#7C3AED", "#8B5CF6", stroke="#6D28D9", sw=0.6))

    # 7. Mode-Specific Routes & Callout Pins
    if mode == "spectator":
        # Yellow Entry Route: Front Entrance -> Check-in -> Concave Gate -> Central Main Aisle
        svg.append(iso_route(p, [(47.5, 81), (47.5, 75), (60, 75), (60, 72), (47.5, 72), (47.5, 59), (47.5, 42), (47.5, 22)], "#F59E0B", width=3.4, marker_id="arrAmber"))
        # Blue Exit & Award Route: Arena -> Concave Exit -> Award Queue -> Photo Wall -> Exit
        svg.append(iso_route(p, [(44, 54), (44, 68), (22, 68), (15, 74), (27, 79), (44, 81)], "#2563EB", width=3.4, marker_id="arrBlue"))

        # Landmark Banners (cleanly spaced with ZERO overlap)
        svg.append(iso_tag_banner(p, 47.5, 84.5, 0.5, "主出入口 · 凹字检录", "Entrance & Exit", bg="#2563EB", w=124))
        svg.append(iso_tag_banner(p, 73, 81, 1.5, "综合服务台 / 报到处", "Check-in & Info Desk", bg="#0F2942", w=126))
        svg.append(iso_tag_banner(p, 26, 78, 3.0, "荣耀拍照打卡墙", "", bg="#E11D48", w=92))
        svg.append(iso_tag_banner(p, 35, 67, 7.6, "主舞台 · 开幕与任务发布", "Main Stage & Big Screen", bg="#F59E0B", fg="#0F172A", sub_fg="#451A03", w=138))
        svg.append(iso_tag_banner(p, 9, 73, 1.5, "分奖等领奖通道", "金/一(双道)/二/三等", bg="#D97706", w=114))
        svg.append(iso_tag_banner(p, 66, 67, 3.6, "领队休息区", "家长/领队等候", bg="#475569", w=86))
        svg.append(iso_tag_banner(p, 88, 66, 3.6, "独立成统区", "非工作人员止步", bg="#334155", w=92))
        svg.append(iso_tag_banner(p, 12, 1, 16.5, "挑战区 · 仅限选手与裁判", "铁马内领队与家长止步", bg="#475569", w=136))

        # Floating Level Pins matching bottom legend grid (carefully offset with zero collision)
        svg.append(iso_pin(p, 24, 50, 1.5, "QA", "#10B981", dx=-2, dy=-22))
        svg.append(iso_pin(p, 61, 50, 1.5, "QB", "#14B8A6", dx=-4, dy=-22))
        svg.append(iso_pin(p, 81, 50, 1.5, "QC", "#22C55E", dx=10, dy=-20))
        svg.append(iso_pin(p, 22, 39, 1.5, "TB", "#0284C7", dx=-24, dy=-22))
        svg.append(iso_pin(p, 71, 39, 1.5, "TA", "#2563EB", dx=16, dy=-22))
        svg.append(iso_pin(p, 22, 25, 1.5, "RA", "#E11D48", dx=-26, dy=-20))
        svg.append(iso_pin(p, 71, 25, 1.5, "RB", "#DC2626", dx=18, dy=-22))
        svg.append(iso_pin(p, 25, 9,  1.5, "X",  "#7C3AED", dx=6, dy=-24))
        svg.append(iso_pin(p, 62, 10, 1.5, "J",  "#D97706", dx=12, dy=-28))
        svg.append(iso_pin(p, 82, 10, 1.5, "G",  "#9F1239", dx=24, dy=-24))
        svg.append(iso_pin(p, 7,  54, 4.0, "修", "#DC2626", dx=-38, dy=-28))

        # WC badges
        svg.append(iso_tag_banner(p, -3, 62, 2.5, "WC", "", bg="#64748B", w=32))
        svg.append(iso_tag_banner(p, 98, 56, 2.0, "WC", "", bg="#64748B", w=32))

    else:
        # OPS MODE: Backstage 4 Operational Flows
        # 1. Red: Scoring Sheet Flow (Arena -> Central Aisle -> Scoring Hub Front Desk)
        svg.append(iso_route(p, [(24, 14), (47.5, 14), (47.5, 48), (62, 56), (82, 62)], "#DC2626", width=3.4, marker_id="arrRed"))
        # 2. Green: Green-Vest Escort & Map-Swap Flow (Supply Table <-> Mats & Maintenance Zones)
        svg.append(iso_route(p, [(47.5, 30), (22, 30), (12, 54)], "#059669", width=3.2, dashed=True, marker_id="arrGreen"))
        svg.append(iso_route(p, [(47.5, 30), (74, 30), (84, 54)], "#059669", width=3.2, dashed=True, marker_id="arrGreen"))
        # 3. Amber: Award Queue & Sticker Recycle Loop
        svg.append(iso_route(p, [(44, 56), (44, 69), (15, 69), (15, 61)], "#D97706", width=3.2, marker_id="arrAmber"))
        # 4. Purple: Staff Express Lane (Academic Storage Room <-> Control/Front Desk)
        svg.append(iso_route(p, [(96, 15), (96, 74), (79, 76)], "#7C3AED", width=3.2, dashed=True, marker_id="arrPurple"))

        # Unified Non-Overlapping Station Badges (M1–M8 + 补 + 快)
        svg.append(iso_station_badge(p, 95, 10, 4.5, "M2", "#7C3AED", "封闭学术物料室", "独立上锁·逐箱签收", dx=-28, dy=-42, align="center"))
        svg.append(iso_station_badge(p, 47.5, 30, 2.5, "补", "#0D9488", "中央学术补料桌", "备用图+3分钟换图", dx=0, dy=-36, align="center"))
        svg.append(iso_station_badge(p, 9,  54, 4.5, "M6", "#EA580C", "A/B 维修区", "绿马甲护送往返", dx=-52, dy=-42, align="left"))
        svg.append(iso_station_badge(p, 33.5, 62, 8.8, "M7", "#BE185D", "控台 / 主舞台", "对讲翻页·大屏计时", dx=-4, dy=-28, align="center"))
        svg.append(iso_station_badge(p, 13, 72, 2.5, "M8", "#D97706", "领奖分流与回收", "一等双道·收回贴纸", dx=-38, dy=26, align="left"))
        svg.append(iso_station_badge(p, 47.5, 59, 3.0, "M5", "#059669", "凹字形秩序防线", "铁马+一米线+应急口", dx=-28, dy=48, align="left"))
        svg.append(iso_station_badge(p, 70, 76, 2.5, "M1", "#0F2942", "总控台 / 报到", "唯一台账·专麦·M4签到", dx=-4, dy=46, align="center"))
        svg.append(iso_station_badge(p, 84, 65, 2.5, "M3", "#DC2626", "独立成统中心", "4项初检·双人复核", dx=34, dy=36, align="right"))
        svg.append(iso_station_badge(p, 96, 46, 1.5, "快", "#6D28D9", "员工快速通道", "访客禁入", dx=36, dy=-12, align="right"))

    return f'<svg viewBox="0 0 820 560" width="100%" height="100%" xmlns="http://www.w3.org/2000/svg">{"".join(svg)}</svg>'


POSTER_CSS = """
* { box-sizing: border-box; margin: 0; padding: 0; }
html, body {
  width: 1200px;
  height: 840px;
  overflow: hidden;
  background: #FFFFFF;
  font-family: 'PingFang SC', 'Hiragino Sans GB', 'Microsoft YaHei', -apple-system, sans-serif;
  -webkit-font-smoothing: antialiased;
}
.poster {
  width: 1200px;
  height: 840px;
  padding: 20px 26px 20px;
  display: flex;
  flex-direction: column;
  gap: 14px;
  background: #FFFFFF;
}

/* Swiss-Editorial Top Header */
.top-bar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 18px;
}
.brand-group { display: flex; align-items: center; gap: 16px; }
.brand-box {
  background: #D91E36;
  color: #FFFFFF;
  border-radius: 6px;
  padding: 10px 16px;
  min-width: 162px;
}
.brand-box.navy { background: #0F2942; }
.b-top { font-size: 16px; font-weight: 900; letter-spacing: 0.8px; line-height: 1.15; }
.b-sub { font-size: 9.5px; opacity: 0.9; margin-top: 2px; font-weight: 600; letter-spacing: 0.4px; }
.head-text .kicker { font-size: 10.5px; font-weight: 800; color: #D91E36; letter-spacing: 1.4px; margin-bottom: 2px; }
.head-text.navy .kicker { color: #1D63DC; }
.head-text h1 { font-size: 27px; font-weight: 900; color: #0F172A; letter-spacing: -0.3px; line-height: 1.15; }
.head-meta { text-align: right; }
.hm-main { font-size: 15px; font-weight: 800; color: #0F2942; }
.hm-sub { font-size: 11px; color: #64748B; margin-top: 3px; font-weight: 600; }

/* Middle Main Row: 65% Bird's-Eye Map + 35% Info Stack */
.mid-row {
  flex: 1;
  min-height: 0;
  display: grid;
  grid-template-columns: 1.82fr 1fr;
  gap: 16px;
}
.map-panel {
  position: relative;
  background: #EFF2F6;
  border-radius: 10px;
  border: 1px solid #E2E8F0;
  overflow: hidden;
  display: flex;
  align-items: center;
  justify-content: center;
}
.map-kicker {
  position: absolute;
  top: 12px;
  left: 14px;
  font-size: 10px;
  font-weight: 800;
  color: #64748B;
  letter-spacing: 1.6px;
}
.map-mini-leg {
  position: absolute;
  bottom: 12px;
  left: 12px;
  background: rgba(255, 255, 255, 0.94);
  border: 1px solid #DCE4EE;
  border-radius: 7px;
  padding: 7px 12px;
  display: flex;
  flex-direction: column;
  gap: 5px;
  font-size: 10.5px;
  font-weight: 700;
  color: #334155;
  box-shadow: 0 3px 10px rgba(15, 23, 42, 0.06);
}
.ml-item { display: flex; align-items: center; gap: 7px; }
.ml-line { width: 18px; height: 3.5px; border-radius: 99px; display: inline-block; }

/* Right Info Stack */
.right-stack {
  display: flex;
  flex-direction: column;
  gap: 11px;
  min-height: 0;
}
.kpi-strip {
  display: grid;
  grid-template-columns: repeat(4, 1fr);
  gap: 8px;
}
.kpi-tile {
  border-radius: 7px;
  padding: 10px 9px;
  color: #FFFFFF;
}
.kt-red   { background: #D91E36; }
.kt-navy  { background: #0F2942; }
.kt-light { background: #F8FAFC; color: #0F172A; border: 1px solid #E2E8F0; }
.kt-amber { background: #F5B800; color: #0F172A; }
.kt-num { font-size: 20px; font-weight: 900; line-height: 1.1; }
.kt-lbl { font-size: 9.8px; font-weight: 700; margin-top: 3px; opacity: 0.92; }

.steps-box { flex-shrink: 0; }
.sec-lbl { font-size: 13px; font-weight: 800; color: #0F2942; margin-bottom: 7px; }
.sec-lbl span { font-size: 10.5px; color: #64748B; font-weight: 600; margin-left: 5px; }
.steps-grid {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 8px;
}
.step-card {
  border-radius: 7px;
  padding: 9px 10px;
  border: 1px solid transparent;
}
.sc-1 { background: #F8FAFC; border-color: #E2E8F0; }
.sc-2 { background: #FFF8DC; border-color: #FDE68A; }
.sc-3 { background: #F8FAFC; border-color: #E2E8F0; }
.sc-4 { background: #EFF6FF; border-color: #BFDBFE; }
.step-num {
  width: 18px; height: 18px; border-radius: 50%; color: #FFF; font-size: 10.5px; font-weight: 800;
  display: inline-flex; align-items: center; justify-content: center; margin-bottom: 5px;
}
.step-t { font-size: 11.2px; font-weight: 800; color: #0F172A; line-height: 1.3; margin-bottom: 2px; }
.step-d { font-size: 9.6px; color: #475569; line-height: 1.38; }

.notes-card {
  background: #F8FAFC;
  border: 1px solid #E2E8F0;
  border-radius: 8px;
  padding: 10px 12px;
  flex: 1;
  display: flex;
  flex-direction: column;
  justify-content: center;
  gap: 7px;
}
.note-row { display: flex; align-items: flex-start; gap: 8px; font-size: 10.2px; line-height: 1.42; color: #334155; }
.note-ic {
  width: 18px; height: 18px; border-radius: 50%; flex-shrink: 0; font-size: 10px; font-weight: 800;
  display: inline-flex; align-items: center; justify-content: center; margin-top: 1px;
}
.ni-red  { background: #FEE2E2; color: #DC2626; }
.ni-blue { background: #DBEAFE; color: #1D4ED8; }
.ni-amb  { background: #FEF3C7; color: #B45309; }

.dark-legend {
  background: #0F2942;
  color: #F8FAFC;
  border-radius: 8px;
  padding: 9px 12px;
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 6px 12px;
  font-size: 9.8px;
  font-weight: 600;
}
.dl-item { display: flex; align-items: center; gap: 7px; }
.dl-sw { width: 16px; height: 4px; border-radius: 99px; display: inline-block; flex-shrink: 0; }
.dl-box { width: 12px; height: 12px; border-radius: 3px; display: inline-block; flex-shrink: 0; }

/* Bottom Color-Coded Zone Legend Strip */
.bottom-strip {
  display: grid;
  grid-template-columns: 124px 1fr;
  gap: 10px;
  background: #F4F6F9;
  border: 1px solid #E2E8F0;
  border-radius: 10px;
  padding: 10px;
}
.bs-anchor {
  background: #D91E36;
  color: #FFFFFF;
  border-radius: 7px;
  padding: 12px;
  display: flex;
  flex-direction: column;
  justify-content: center;
}
.bs-anchor.navy { background: #0F2942; }
.bs-anchor .t { font-size: 14px; font-weight: 900; line-height: 1.25; }
.bs-anchor .s { font-size: 10px; opacity: 0.88; margin-top: 4px; font-weight: 600; }

.legend-grid {
  display: grid;
  grid-template-columns: repeat(6, minmax(0, 1fr));
  gap: 7px;
}
.leg-card {
  background: #FFFFFF;
  border: 1px solid #E2E8F0;
  border-radius: 7px;
  padding: 7px 8px;
  display: flex;
  align-items: center;
  gap: 8px;
}
.leg-card.hl { background: #FFFBEB; border: 1px dashed #F59E0B; }
.leg-badge {
  width: 28px; height: 28px; border-radius: 50%; color: #FFFFFF;
  font-size: 10.5px; font-weight: 900; flex-shrink: 0;
  display: inline-flex; align-items: center; justify-content: center;
}
.leg-txt .lc-code { font-size: 9px; font-weight: 800; letter-spacing: 0.3px; }
.leg-txt .lc-name { font-size: 11.2px; font-weight: 800; color: #0F172A; line-height: 1.2; }
.leg-txt .lc-sub  { font-size: 8.8px; color: #64748B; margin-top: 1px; }
"""

def render_poster(name, out_png, cfg):
    leg_cards = []
    for item in cfg["legend_cards"]:
        cls = "leg-card hl" if item.get("hl") else "leg-card"
        leg_cards.append(f"""
        <div class="{cls}">
          <span class="leg-badge" style="background:{item['color']};">{html.escape(item['pin'])}</span>
          <div class="leg-txt">
            <div class="lc-code" style="color:{item['color']};">{html.escape(item['code'])}</div>
            <div class="lc-name">{html.escape(item['name'])}</div>
            <div class="lc-sub">{html.escape(item['sub'])}</div>
          </div>
        </div>
        """)

    kpis_html = "".join(
        f'<div class="kpi-tile {k["cls"]}"><div class="kt-num">{html.escape(k["num"])}</div><div class="kt-lbl">{html.escape(k["lbl"])}</div></div>'
        for k in cfg["kpis"]
    )
    steps_html = "".join(
        f'<div class="step-card sc-{i}"><span class="step-num" style="background:{st["c"]};">{i}</span><div class="step-t">{html.escape(st["t"])}</div><div class="step-d">{html.escape(st["d"])}</div></div>'
        for i, st in enumerate(cfg["steps"], 1)
    )
    notes_html = "".join(
        f'<div class="note-row"><span class="note-ic {n["ic_cls"]}">{n["ic"]}</span><div><strong>{html.escape(n["b"])}</strong>{html.escape(n["d"])}</div></div>'
        for n in cfg["notes"]
    )
    dark_leg_html = "".join(
        f'<div class="dl-item">{dl}</div>' for dl in cfg["dark_legend"]
    )
    mini_leg_html = "".join(
        f'<div class="ml-item"><span class="ml-line" style="background:{ml[0]};"></span><span>{html.escape(ml[1])}</span></div>'
        for ml in cfg["mini_legend"]
    )

    brand_cls = "brand-box navy" if cfg.get("navy_theme") else "brand-box"
    head_cls = "head-text navy" if cfg.get("navy_theme") else "head-text"
    anchor_cls = "bs-anchor navy" if cfg.get("navy_theme") else "bs-anchor"

    doc = f"""<!doctype html>
<html lang="zh-CN">
<head><meta charset="utf-8"><style>{POSTER_CSS}</style></head>
<body>
  <div class="poster">
    <header class="top-bar">
      <div class="brand-group">
        <div class="{brand_cls}">
          <div class="b-top">{html.escape(cfg['brand_top'])}</div>
          <div class="b-sub">{html.escape(cfg['brand_sub'])}</div>
        </div>
        <div class="{head_cls}">
          <div class="kicker">{html.escape(cfg['kicker'])}</div>
          <h1>{html.escape(cfg['title'])}</h1>
        </div>
      </div>
      <div class="head-meta">
        <div class="hm-main">{html.escape(cfg['meta_main'])}</div>
        <div class="hm-sub">{html.escape(cfg['meta_sub'])}</div>
      </div>
    </header>

    <div class="mid-row">
      <div class="map-panel">
        <div class="map-kicker">{html.escape(cfg['map_kicker'])}</div>
        {build_venue_base_svg(cfg['mode'])}
        <div class="map-mini-leg">{mini_leg_html}</div>
      </div>

      <aside class="right-stack">
        <div class="kpi-strip">{kpis_html}</div>
        <div class="steps-box">
          <div class="sec-lbl">{html.escape(cfg['steps_title'])}<span>{html.escape(cfg['steps_sub'])}</span></div>
          <div class="steps-grid">{steps_html}</div>
        </div>
        <div class="notes-card">
          <div class="sec-lbl" style="margin-bottom:2px;">{html.escape(cfg['notes_title'])}<span>{html.escape(cfg['notes_sub'])}</span></div>
          {notes_html}
        </div>
        <div class="dark-legend">{dark_leg_html}</div>
      </aside>
    </div>

    <div class="bottom-strip">
      <div class="{anchor_cls}">
        <div class="t">{html.escape(cfg['anchor_t']).replace(chr(10), '<br>')}</div>
        <div class="s">{html.escape(cfg['anchor_s'])}</div>
      </div>
      <div class="legend-grid">{''.join(leg_cards)}</div>
    </div>
  </div>
</body>
</html>"""

    html_path = os.path.join(SCRATCH, f"{name}.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(doc)
    subprocess.run([
        CHROME,
        "--headless=new",
        "--disable-gpu",
        "--hide-scrollbars",
        "--force-device-scale-factor=2",
        "--window-size=1200,840",
        f"--screenshot={out_png}",
        f"file://{html_path}",
    ], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    print(f"Rendered {out_png} ({os.path.getsize(out_png)//1024} KB)")


# POSTER 12: Spectator / Team / Leader Bird's-Eye Venue Guide
render_poster(
    name="12-jbc-spectator-venue-guide",
    out_png=OUT_12,
    cfg={
        "mode": "spectator",
        "navy_theme": False,
        "brand_top": "BOTBALL · JBC",
        "brand_sub": "国际教育机器人大会标准导览",
        "kicker": "JUNIOR BOTBALL CHALLENGE · VISITOR & TEAM GUIDE",
        "title": "JBC 场馆立体鸟瞰导览 · 选手与领队一页图",
        "meta_main": "城市站 / 亚洲分会通用示范版",
        "meta_sub": "可直接替换站名打印 A2/A3 导览牌或发《领队须知包》",
        "map_kicker": "ARENA BIRD'S-EYE VIEW · 四层递进分龄标准布局",
        "mini_legend": [
            ("#F59E0B", "入场检录动线（黄线）"),
            ("#2563EB", "领奖与退场动线（蓝线）"),
        ],
        "kpis": [
            {"cls": "kt-red",   "num": "8 大", "lbl": "挑战级别分区"},
            {"cls": "kt-navy",  "num": "4 层", "lbl": "由低到高递进"},
            {"cls": "kt-light", "num": "2 条", "lbl": "单向进退动线"},
            {"cls": "kt-amber", "num": "5 道", "lbl": "领奖分流通道"},
        ],
        "steps_title": "入场与挑战 4 步走",
        "steps_sub": "Your Visit Flow",
        "steps": [
            {"c": "#D91E36", "t": "报到领袋与贴号", "d": "大机构按分校领蓝色分装袋，佩清晰队号号码布。"},
            {"c": "#D97706", "t": "沿黄线过凹字门", "d": "按地面黄线经中央主通道，看四面色柱找对应分区。"},
            {"c": "#0F2942", "t": "领队退场开始计时", "d": "讲清获奖门槛后领队退至休息区，复述任务后启动。"},
            {"c": "#2563EB", "t": "沿蓝线领奖退场", "d": "凭奖等贴纸入平行通道领奖拍照，由领队核验带出。"},
        ],
        "notes_title": "现场文明与安全须知",
        "notes_sub": "Please Note",
        "notes": [
            {"ic": "✕", "ic_cls": "ni-red",  "b": "铁马内仅限选手与裁判：", "d": "领队与家长请移步领队休息区或观摩层，切勿隔栏喊话或招手指导。"},
            {"ic": "⚡", "ic_cls": "ni-amb",  "b": "零件故障不离场自走：", "d": "举手呼绿马甲秩序志愿者护送前往 A/B/C/D 维修区，原路护送返回。"},
            {"ic": "i", "ic_cls": "ni-blue", "b": "走散、失物与咨询求助：", "d": "请第一时间前往大厅「综合服务台」（配专用寻人广播话筒）。"},
        ],
        "dark_legend": [
            '<span class="dl-sw" style="background:#F59E0B;"></span><span>入场检录动线</span>',
            '<span class="dl-sw" style="background:#3B82F6;"></span><span>领奖退场动线</span>',
            '<span class="dl-box" style="background:repeating-linear-gradient(45deg,#475569,#475569 2px,#1E293B 2px,#1E293B 5px);border:1px solid #94A3B8;"></span><span>领队/家长止步区</span>',
            '<span class="dl-sw" style="background:#FACC15;"></span><span>高组别集中充电带</span>',
        ],
        "anchor_t": "挑战分区\n全级别图例",
        "anchor_s": "对应场内四面色柱",
        "legend_cards": [
            {"pin": "QA", "code": "Tier 1 · 绿", "name": "启蒙级 A", "sub": "前排左翼 · 低龄搭建", "color": "#10B981"},
            {"pin": "QB", "code": "Tier 1 · 青", "name": "启蒙级 B", "sub": "前排右翼 · 1×3 横排", "color": "#14B8A6"},
            {"pin": "QC", "code": "Tier 1 · 翠", "name": "启蒙级 C", "sub": "前排右翼 · 4×1 竖排", "color": "#22C55E"},
            {"pin": "TB", "code": "Tier 2 · 天蓝", "name": "探索级 B", "sub": "二层左翼 · 散件入场", "color": "#0284C7"},
            {"pin": "TA", "code": "Tier 2 · 宝蓝", "name": "探索级 A", "sub": "二层右翼 · 临充电带", "color": "#2563EB"},
            {"pin": "RA", "code": "Tier 3 · 玫红", "name": "入门级 A", "sub": "三层左翼 · 60分达标", "color": "#E11D48"},
            {"pin": "RB", "code": "Tier 3 · 正红", "name": "入门级 B", "sub": "三层右翼 · 全自主首级", "color": "#DC2626"},
            {"pin": "X",  "code": "Tier 4 · 紫", "name": "新秀级", "sub": "后排安静区 · 双充电带", "color": "#7C3AED"},
            {"pin": "J",  "code": "Tier 4 · 橙", "name": "进阶级", "sub": "后排右翼 · 深度调试", "color": "#D97706"},
            {"pin": "G",  "code": "Tier 4 · 绛红", "name": "高手级", "sub": "后排远端 · 全自主进阶", "color": "#9F1239"},
            {"pin": "修", "code": "现场支援", "name": "维修区 A/B/C/D", "sub": "紧贴铁马 · 绿马甲护送", "color": "#DC2626", "hl": True},
            {"pin": "奖", "code": "荣誉通道", "name": "分奖等领奖区", "sub": "一等拆双道 · 回收贴纸", "color": "#D97706", "hl": True},
        ],
    },
)

# POSTER 13: Committee Internal Operations & Emergency Dispatch Bird's-Eye Map
render_poster(
    name="13-jbc-ops-flow-birdseye",
    out_png=OUT_13,
    cfg={
        "mode": "ops",
        "navy_theme": True,
        "brand_top": "JBC 组委会总控",
        "brand_sub": "活动日后台协同与调度一页图",
        "kicker": "ORGANIZING COMMITTEE · ONSITE OPERATIONS & DISPATCH MAP",
        "title": "活动日后台运营、物料补给与成统闭环鸟瞰图",
        "meta_main": "组委会内部执行版（9 大模块）",
        "meta_sub": "供总控、裁判长、成统与秩序组长 T-1 培训及现场夹板对照",
        "map_kicker": "BACKSTAGE OPERATIONS VIEW · 四条核心保障流线",
        "mini_legend": [
            ("#DC2626", "计分单分批回收流（红线）"),
            ("#059669", "绿马甲护送与 3 分钟换图流（绿虚线）"),
            ("#7C3AED", "工作人员专用快速通道（紫虚线）"),
        ],
        "kpis": [
            {"cls": "kt-navy",  "num": "9 大", "lbl": "业务模块落位"},
            {"cls": "kt-red",   "num": "≤3 分", "lbl": "换图机动响应"},
            {"cls": "kt-light", "num": "4 项", "lbl": "前置收单初检"},
            {"cls": "kt-amber", "num": "6 红线", "lbl": "成统放行强检"},
        ],
        "steps_title": "活动日协同 4 条铁律",
        "steps_sub": "Core Ops Rules",
        "steps": [
            {"c": "#0F2942", "t": "唯一总控流水台账", "d": "调组（原号不变）、补报（加表尾）与特批全入唯一台账。"},
            {"c": "#059669", "t": "一线裁判绝不离岗", "d": "维修/如厕全交绿马甲护送，换图专线呼换图机动员。"},
            {"c": "#DC2626", "t": "分批交单与录复分离", "d": "严禁压单，上下午独立分袋；录入员绝不同点「已复核」。"},
            {"c": "#7C3AED", "t": "核心原件自有押运", "d": "撤场全部原始纸质计分单、电脑与余量奖牌自有团队回库。"},
        ],
        "notes_title": "高频突发应急速查",
        "notes_sub": "Quick Escalation",
        "notes": [
            {"ic": "⚡", "ic_cls": "ni-amb",  "b": "现场断网 / 系统波动：", "d": "纸质单据照常流转，立即切本地离线校验公式表双人录入，绝不中断节奏。"},
            {"ic": "!", "ic_cls": "ni-red",  "b": "规则争议 / 情绪沟通：", "d": "秩序员微笑引流至综合服务台，由总仲裁持规则原文与原单理性说明。"},
            {"ic": "✓", "ic_cls": "ni-blue", "b": "计分单口径统一：", "d": "岗前全员对照 jbc-scoring-sheet.itccc.app：纯数字裁判号、先签字后放行。"},
        ],
        "dark_legend": [
            '<span class="dl-sw" style="background:#EF4444;"></span><span>计分单分批回收流</span>',
            '<span class="dl-sw" style="background:#10B981;"></span><span>换图补料与护送流</span>',
            '<span class="dl-sw" style="background:#F59E0B;"></span><span>领奖分流与贴纸回收</span>',
            '<span class="dl-sw" style="background:#A78BFA;"></span><span>员工快速通道(禁访客)</span>',
        ],
        "anchor_t": "组委会岗位\n场内落位图",
        "anchor_s": "对应 M1–M9 模块",
        "legend_cards": [
            {"pin": "M1", "code": "指挥中心", "name": "总控与服务台", "sub": "唯一台账 · 专用广播麦", "color": "#0F2942"},
            {"pin": "M2", "code": "学术物料", "name": "封闭物料室", "sub": "独立上锁 · 逐箱签收", "color": "#7C3AED"},
            {"pin": "M3", "code": "成绩统计", "name": "独立成统中心", "sub": "2人1桌 · 分桶复核", "color": "#DC2626"},
            {"pin": "M4", "code": "报名志愿", "name": "报到与签到区", "sub": "大机构分校袋 · 提前15分", "color": "#0284C7"},
            {"pin": "M5", "code": "秩序安保", "name": "凹字形防线", "sub": "铁马+一米线+应急口", "color": "#059669"},
            {"pin": "M6", "code": "技术支援", "name": "A/B/C/D 维修区", "sub": "备用零件 · 绿马甲护送", "color": "#EA580C"},
            {"pin": "M7", "code": "仪式控台", "name": "主舞台与控台", "sub": "对讲翻页 · 大屏倒计时", "color": "#BE185D"},
            {"pin": "M8", "code": "颁奖激励", "name": "分流领奖台", "sub": "拆袋竖装 · 专人收贴纸", "color": "#D97706"},
            {"pin": "补", "code": "中央主道", "name": "学术补料桌", "sub": "备用图纸 · 3分钟换图", "color": "#0D9488", "hl": True},
            {"pin": "快", "code": "侧翼隔离", "name": "员工快速通道", "sub": "直连物料室 · 访客禁入", "color": "#6D28D9", "hl": True},
            {"pin": "裁", "code": "十字单元", "name": "一线裁判点位", "sub": "1裁管4队 · 5分钟轮转", "color": "#1D4ED8"},
            {"pin": "摄", "code": "品宣摄影", "name": "1对1跟拍划勾", "sub": "喔图分相册 · 100%覆盖", "color": "#334155"},
        ],
    },
)
