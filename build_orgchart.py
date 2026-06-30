# -*- coding: utf-8 -*-
"""
조직도 자동 생성기 v4 — 4시트(총괄/사업/기술/지원) + raw 1개 입력
Phase 1: SHEET_CONFIG 기반 다중 시트 생성, 총괄 시트 교차 참조
"""
import math
from collections import OrderedDict, defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as GL
from openpyxl.worksheet.properties import PageSetupProperties

# ── 경로 (실행 시 인자 또는 기본값) ──
RAW_PATH = r"c:\Users\songsh1\Desktop\조직도\업로드용 ORG raw 더미데이터_작업.xlsx"
OUT_PATH = r"c:\Users\songsh1\Desktop\org_test\조직도_생성.xlsx"
RAW_SHEET = "260601_더미"
BASE_DATE = "2026.06.01 기준"

# 시트별 담당(소속2) 매핑 — ceo_direct: 대표이사에 직접 연결(담당 박스 생략)
SHEET_CONFIG = [
    {
        "title": "사업(더미)",
        "damdang": ["사업담당", "마케팅담당"],
        "ceo_direct": set(),
        "target_cols": 78,
    },
    {
        "title": "기술(더미)",
        "damdang": ["기술전략담당", "AI/DX담당"],
        "ceo_direct": set(),
        "target_cols": 89,
    },
    {
        "title": "지원(더미)",
        "damdang": [
            "사업관리담당", "재무전략담당", "커뮤니케이션담당", "HR지원담당",
            "(대표직속)",
        ],
        "ceo_direct": {"(대표직속)"},
        "target_cols": 116,
    },
]

NUM_SLOTS = 4
LANE_W = 7
NAME_W = 6
CNT_W = 2
SUB_OFF = 3
GROUP_GAP = 2
START_COL = 3
ROW_MIN, ROW_MAX = 16.0, 52.0
COL_W = 5.0
COL_PX = COL_W * 7 + 5
PAGE_W_PX, PAGE_H_PX = 1587, 1123
ASPECT = PAGE_H_PX / PAGE_W_PX
SLOT_CANDIDATES = [3, 4, 5, 6]
FONT = "netmarble Light"
ROW_H = 26.2
FSZ = 16
HAS_CENTER = False

R_DCNT, R_DNAME, R_DLEAD = 12, 13, 14
R_CCNT, R_CNAME, R_CLEAD = 16, 17, 18
R_LCNT, R_LNAME, R_LLEAD = 16, 17, 18
R_SLOT0 = 20
R_BUS = 11
R_TOTAL = 10
R_BOARD, R_CEO, R_CEONM = 4, 7, 8

C_BOARD = "FFA9C2D1"
C_DAMD = "FF9FC8EE"
C_CTR = "FFB6D7A8"
C_BU = "FFFFCC99"
C_LEAD = "FFFFFFCC"
C_SAUP = "FFD9AFD3"
C_DUTY = "FFFFFFFF"
FC = "FF000000"
LEAD_TITLES = ("본부장", "실장", "센터장", "사업부장", "팀장")


def F(b=False):
    return Font(name=FONT, size=FSZ, bold=b, color=FC)


def FILL(c):
    return PatternFill("solid", fgColor=c)


def ALn(h="center", sh=True):
    return Alignment(horizontal=h, vertical="center", shrink_to_fit=sh)


MED = Side("medium", "FF000000")
THIN = Side("thin", "FF000000")
HAIR = Side("hair", "FF000000")
DASH = Side("dashed", "FF000000")


def setside(ws, col, row, **kw):
    c = ws.cell(row=row, column=col)
    b = c.border
    c.border = Border(
        top=kw.get("top", b.top),
        bottom=kw.get("bottom", b.bottom),
        left=kw.get("left", b.left),
        right=kw.get("right", b.right),
    )


def box(ws, c1, r1, c2, r2, s):
    for cc in range(c1, c2 + 1):
        setside(ws, cc, r1, top=s)
        setside(ws, cc, r2, bottom=s)
    for rr in range(r1, r2 + 1):
        setside(ws, c1, rr, left=s)
        setside(ws, c2, rr, right=s)


def hline(ws, c1, c2, row, s=MED):
    for cc in range(c1, c2 + 1):
        setside(ws, cc, row, top=s)


def vline(ws, col, r1, r2, s=MED):
    for rr in range(r1, r2 + 1):
        setside(ws, col, rr, left=s)


def _num(v):
    try:
        return int(v)
    except (TypeError, ValueError):
        return 999


def load(path):
    ws = openpyxl.load_workbook(path, data_only=True)[RAW_SHEET]
    H = {c.value: i for i, c in enumerate(ws[4]) if c.value}
    g = lambda r, k: (r[H[k]] if k in H else None)
    out = []
    for r in ws.iter_rows(min_row=5, max_row=ws.max_row, values_only=True):
        if not r[0] or g(r, "카운팅대상") != "○":
            continue
        out.append(
            dict(
                s2=g(r, "소속2"),
                s3=g(r, "소속3"),
                s4=g(r, "소속4"),
                s5=g(r, "소속5"),
                o2=_num(g(r, "순서2")),
                o3=_num(g(r, "순서3")),
                o4=_num(g(r, "순서4")),
                name=g(r, "성명(*)"),
                title=g(r, "직책") or "",
            )
        )
    return out


def find_ceo_name(people):
    for p in people:
        if p["s2"] == "대표이사" or (p["title"] and "대표이사" in p["title"]):
            return p["name"]
    return "대표이사"


def new_lane():
    return dict(leader="", ord=999, bands=OrderedDict(), bord={}, direct=[])


def build(people, damdang):
    if damdang == "(대표직속)":
        rows = [p for p in people if (not p["s2"]) and (p["s3"] or p["s4"] or p["s5"])]
    else:
        rows = [p for p in people if p["s2"] == damdang]
    dlead = next(
        (
            p["name"]
            for p in rows
            if not p["s3"] and not p["s4"] and not p["s5"] and "담당" in p["title"]
        ),
        "",
    )
    centers = OrderedDict()
    direct = OrderedDict()
    bord_dir = {}
    for p in rows:
        s3, s4, s5 = p["s3"], p["s4"], p["s5"]
        if not s3 and not s4 and not s5:
            continue
        if not s3 and not s4 and s5:
            direct.setdefault(s5, []).append(p)
            bord_dir.setdefault(s5, p["o3"])
            continue
        ckey = s3 if s3 else "∅" + (s4 or s5 or "?")
        cname = s3 if s3 else ""
        c = centers.setdefault(
            ckey,
            dict(
                name=cname,
                leader="",
                ord=999,
                lanes=OrderedDict(),
                direct=OrderedDict(),
                bord_dir={},
            ),
        )
        c["ord"] = min(c["ord"], p["o2"] * 1000 + p["o3"])
        if s3 and not s4 and not s5 and "센터장" in p["title"]:
            c["leader"] = p["name"]
            continue
        if s3 and not s4:
            c["direct"].setdefault(s5, []).append(p)
            c["bord_dir"].setdefault(s5, p["o3"])
            continue
        ln = c["lanes"].setdefault(s4, new_lane())
        ln["ord"] = min(ln["ord"], p["o3"])
        if not s5:
            if (not ln["leader"]) and any(
                t in p["title"] for t in ("본부장", "실장", "센터장", "팀장")
            ):
                ln["leader"] = p["name"]
                continue
            ln["direct"].append(p)
            continue
        ln["bands"].setdefault(s5, []).append(p)
        ln["bord"][s5] = min(ln["bord"].get(s5, 999), p["o4"])
    centers = OrderedDict(sorted(centers.items(), key=lambda kv: kv[1]["ord"]))
    for c in centers.values():
        c["lanes"] = OrderedDict(sorted(c["lanes"].items(), key=lambda kv: kv[1]["ord"]))
        c["direct"] = OrderedDict(
            sorted(c["direct"].items(), key=lambda kv: c["bord_dir"].get(kv[0], 999))
        )
        for ppl in c["direct"].values():
            ppl.sort(
                key=lambda p: 0 if any(t in p["title"] for t in LEAD_TITLES) else 1
            )
        for ln in c["lanes"].values():
            ln["bands"] = OrderedDict(
                sorted(ln["bands"].items(), key=lambda kv: ln["bord"].get(kv[0], 999))
            )
            for nm, ppl in ln["bands"].items():
                ppl.sort(
                    key=lambda p: 0 if any(t in p["title"] for t in LEAD_TITLES) else 1
                )
    direct = OrderedDict(sorted(direct.items(), key=lambda kv: bord_dir.get(kv[0], 999)))
    for ppl in direct.values():
        ppl.sort(key=lambda p: 0 if any(t in p["title"] for t in LEAD_TITLES) else 1)
    return dlead, centers, direct


def split_lead(ppl):
    if ppl and any(t in ppl[0]["title"] for t in LEAD_TITLES):
        return ppl[0]["name"], ppl[1:]
    return "", ppl


def pack(n, H):
    if n <= 0:
        return [0]
    if n <= H:
        return [n]
    C = max(2, math.ceil(n / (H + 1)))
    base, rem = divmod(n, C)
    return [base + 1] * rem + [base] * (C - rem)


def band_pos(heights):
    pos = []
    for c, h in enumerate(heights):
        for s in range(h):
            pos.append((c, s))
    return pos


def lane_ncols(ln):
    return len(pack(len(ln["bands"]), NUM_SLOTS)) if ln["bands"] else 1


def plan(groups, ceo_direct):
    global HAS_CENTER, R_CCNT, R_CNAME, R_CLEAD, R_LCNT, R_LNAME, R_LLEAD, R_SLOT0, ROW_H, FSZ
    HAS_CENTER = any(c["name"] for _, cs, _ in groups for c in cs.values())
    if HAS_CENTER:
        R_CCNT, R_CNAME, R_CLEAD = 16, 17, 18
        R_LCNT, R_LNAME, R_LLEAD = 20, 21, 22
        R_SLOT0 = 24
    else:
        R_LCNT, R_LNAME, R_LLEAD = 16, 17, 18
        R_SLOT0 = 20
    slot_mrows = defaultdict(int)
    dir_mrows = 0
    directlane_rows = 0
    GRID = 1
    for _, cs, direct in groups:
        for c in cs.values():
            for ln in c["lanes"].values():
                n = len(ln["bands"])
                ln["heights"] = pack(n, NUM_SLOTS) if n else [0]
                ln["pos"] = band_pos(ln["heights"])
                if n:
                    GRID = max(GRID, max(ln["heights"]))
                for i, (nm, ppl) in enumerate(ln["bands"].items()):
                    _, m = split_lead(ppl)
                    s = ln["pos"][i][1]
                    slot_mrows[s] = max(
                        slot_mrows[s], math.ceil(len(m) / 2) if m else 1
                    )
                if not ln["bands"] and ln["direct"]:
                    directlane_rows = max(
                        directlane_rows, math.ceil(len(ln["direct"]) / 2)
                    )
            for nm, ppl in c["direct"].items():
                _, m = split_lead(ppl)
                dir_mrows = max(dir_mrows, math.ceil(len(m) / 2) if m else 1)
        for nm, ppl in direct.items():
            _, m = split_lead(ppl)
            dir_mrows = max(dir_mrows, math.ceil(len(m) / 2) if m else 1)
    slot_row = {}
    cur = R_SLOT0
    for s in range(GRID):
        mr = max(1, slot_mrows.get(s, 1))
        slot_row[s] = dict(row=cur, mrows=mr)
        cur += 6 + mr
    cur = max(cur, R_SLOT0 + directlane_rows + 1)
    dir_label = cur
    dir_row = cur + 1
    dir_mrows = max(1, dir_mrows)
    last = dir_row + 6 + dir_mrows
    col = START_COL
    layout = []
    for damdang, cs, direct in groups:
        gs = col
        clist = []
        for ck, c in cs.items():
            ccs = col
            lanes = []
            for lk, ln in c["lanes"].items():
                w = lane_ncols(ln) * LANE_W
                lanes.append((col, w, lk, ln))
                col += w
            clist.append(
                dict(
                    name=c["name"],
                    leader=c["leader"],
                    cstart=ccs,
                    cend=col - 1,
                    lanes=lanes,
                    direct=c["direct"],
                )
            )
        layout.append(dict(damdang=damdang, gs=gs, ge=col - 1, centers=clist, direct=direct))
        col += GROUP_GAP
    used_end = col - GROUP_GAP - 1
    raw_blocks = []
    for G in layout:
        ceo = G["damdang"] in ceo_direct
        for C in G["centers"]:
            if C["direct"]:
                raw_blocks.append([C["cstart"], "* 센터 직속", C["direct"], False])
        if G["direct"]:
            raw_blocks.append(
                [
                    G["gs"],
                    "* 대표이사 직속" if ceo else "* 담당 직속",
                    G["direct"],
                    ceo,
                ]
            )
    raw_blocks.sort(key=lambda b: b[0])
    dir_blocks = []
    place = START_COL
    for anchor, label, orgs, solid in raw_blocks:
        st = max(anchor, place)
        dir_blocks.append((st, label, orgs, solid))
        place = st + len(orgs) * LANE_W + GROUP_GAP
    used_end = max(used_end, place - GROUP_GAP - 1)
    ROW_H = min(ROW_MAX, max(ROW_MIN, 0.75 * ASPECT * used_end * COL_PX / last))
    FSZ = int(round(0.6 * ROW_H))
    return slot_row, dir_label, dir_row, dir_mrows, last, layout, used_end, dir_blocks


def merge_name(ws, col, row, w, text, color, side=MED, bottom=HAIR, rows=1):
    ws.merge_cells(
        start_row=row, start_column=col, end_row=row + rows - 1, end_column=col + w - 1
    )
    c = ws.cell(row=row, column=col, value=text)
    c.font = F(True)
    c.fill = FILL(color)
    c.alignment = ALn()
    box(ws, col, row, col + w - 1, row + rows - 1, side)
    if bottom:
        for cc in range(col, col + w):
            setside(ws, cc, row + rows - 1, bottom=bottom)


def FM():
    return Font(name=FONT, size=max(10, int(FSZ * 0.66)), color=FC)


def draw_members(ws, col, row0, members):
    last = row0 - 1
    for i, p in enumerate(members):
        r = row0 + i // 2
        cc = col + (0 if i % 2 == 0 else SUB_OFF)
        x = ws.cell(row=r, column=cc, value=p["name"])
        x.font = FM()
        x.alignment = Alignment(vertical="center")
        last = r
    return max(last, row0 - 1)


def draw_saup(ws, col, srow, mrows, name, ppl):
    Ln = col + NAME_W - 1
    lead, mem = split_lead(ppl)
    nm, duty, ld, mem0 = srow + 1, srow + 2, srow + 4, srow + 5
    last_mem = mem0 + mrows - 1
    ws.merge_cells(
        start_row=srow, start_column=col, end_row=srow, end_column=col + CNT_W - 1
    )
    cc = ws.cell(
        row=srow,
        column=col,
        value="=COUNTA(%s%d:%s%d)" % (GL(col), ld, GL(Ln), last_mem),
    )
    cc.font = F(False)
    cc.alignment = ALn("left", False)
    for k in range(col, col + CNT_W):
        setside(ws, k, srow, bottom=THIN)
    merge_name(ws, col, nm, NAME_W, name, C_SAUP, side=THIN)
    merge_name(ws, col, duty, NAME_W, "", C_DUTY, side=THIN, bottom=None, rows=2)
    merge_name(ws, col, ld, NAME_W, lead, C_LEAD, side=THIN)
    box(ws, col, nm, Ln, ld, THIN)
    draw_members(ws, col, mem0, mem)
    return "%s%d" % (GL(col), srow)


def draw_header(ws, col, w, cnt_row, name_row, lead_row, name, leader, fill, countval):
    hw = w - 1
    merge_name(ws, col, name_row, hw, name, fill, side=MED)
    merge_name(ws, col, lead_row, hw, leader, C_LEAD, side=MED)
    box(ws, col, name_row, col + hw - 1, lead_row, MED)
    ws.merge_cells(
        start_row=cnt_row, start_column=col, end_row=cnt_row, end_column=col + CNT_W - 1
    )
    cc = ws.cell(row=cnt_row, column=col, value=countval)
    cc.font = F(True)
    cc.alignment = ALn("left", False)
    for k in range(col, col + CNT_W):
        setside(ws, k, cnt_row, bottom=MED)
    return "%s%d" % (GL(col), cnt_row)


def render_org_sheet(
    ws,
    groups,
    dleads,
    ceo_direct,
    ceo_name,
    slot_row,
    dir_label,
    dir_row,
    dir_mrows,
    last_row,
    layout,
    used_end,
    dir_blocks,
):
    for r in range(1, last_row + 3):
        ws.row_dimensions[r].height = ROW_H
    for c in range(1, used_end + 2):
        ws.column_dimensions[GL(c)].width = COL_W
    dcell = ws.cell(row=R_BOARD, column=used_end, value=BASE_DATE)
    dcell.font = F(False)
    dcell.alignment = Alignment(horizontal="right", vertical="center")
    dir_count = {}
    for st, label, orgs, solid in dir_blocks:
        bd = THIN if solid else DASH
        ws.cell(row=dir_label, column=st, value=label).font = F(False)
        dcol = st
        refs = []
        for nm, ppl in orgs.items():
            Ln = dcol + NAME_W - 1
            lead, mem = split_lead(ppl)
            nm_r, duty_r, ld_r, m_r = dir_row + 1, dir_row + 2, dir_row + 4, dir_row + 5
            lastm = m_r + dir_mrows - 1
            ws.merge_cells(
                start_row=dir_row,
                start_column=dcol,
                end_row=dir_row,
                end_column=dcol + CNT_W - 1,
            )
            cc = ws.cell(
                row=dir_row,
                column=dcol,
                value="=COUNTA(%s%d:%s%d)" % (GL(dcol), ld_r, GL(Ln), lastm),
            )
            cc.font = F(False)
            cc.alignment = ALn("left", False)
            merge_name(ws, dcol, nm_r, NAME_W, nm, C_SAUP, side=THIN)
            merge_name(ws, dcol, duty_r, NAME_W, "", C_DUTY, side=THIN, bottom=None, rows=2)
            merge_name(ws, dcol, ld_r, NAME_W, lead, C_LEAD, side=THIN)
            box(ws, dcol, dir_row, Ln, lastm, bd)
            draw_members(ws, dcol, m_r, mem)
            refs.append("%s%d" % (GL(dcol), dir_row))
            dcol += LANE_W
        dir_count[id(orgs)] = refs
    damd_cells = []
    centers_xy = []
    for G in layout:
        damdang = G["damdang"]
        ceo_d = damdang in ceo_direct
        lane_cnt_cells = []
        for C in G["centers"]:
            center_cnt = []
            for col, w, lk, ln in C["lanes"]:
                band_cells = []
                for i, (bnm, ppl) in enumerate(ln["bands"].items()):
                    ci, si = ln["pos"][i]
                    band_cells.append(
                        draw_saup(
                            ws,
                            col + ci * LANE_W,
                            slot_row[si]["row"],
                            slot_row[si]["mrows"],
                            bnm,
                            ppl,
                        )
                    )
                if band_cells:
                    cval = "=SUM(COUNTA(%s%d),%s)" % (
                        GL(col),
                        R_LLEAD,
                        ",".join(band_cells),
                    )
                elif ln["direct"]:
                    end = draw_members(ws, col, R_SLOT0, ln["direct"])
                    cval = "=COUNTA(%s%d:%s%d)" % (
                        GL(col),
                        R_LLEAD,
                        GL(col + NAME_W - 1),
                        end,
                    )
                else:
                    cval = "=COUNTA(%s%d)" % (GL(col), R_LLEAD)
                lc = draw_header(
                    ws, col, w, R_LCNT, R_LNAME, R_LLEAD, lk, ln["leader"], C_BU, cval
                )
                center_cnt.append(lc)
                lane_cnt_cells.append(lc)
            cdir = dir_count.get(id(C["direct"]), [])
            if HAS_CENTER and C["name"]:
                cw = C["cend"] - C["cstart"] + 1
                draw_header(
                    ws,
                    C["cstart"],
                    cw,
                    R_CCNT,
                    R_CNAME,
                    R_CLEAD,
                    C["name"],
                    C["leader"],
                    C_CTR,
                    "=SUM(COUNTA(%s%d),%s)"
                    % (
                        GL(C["cstart"]),
                        R_CLEAD,
                        ",".join(center_cnt + cdir) if (center_cnt + cdir) else "0",
                    ),
                )
            lane_cnt_cells += cdir
        gdir = dir_count.get(id(G["direct"]), [])
        gs, ge = G["gs"], G["ge"]
        cen = (gs + ge - 1) // 2
        ws.merge_cells(
            start_row=R_DCNT, start_column=cen, end_row=R_DCNT, end_column=min(cen + 2, ge - 1)
        )
        allcells = lane_cnt_cells + gdir
        if ceo_d:
            merge_name(ws, gs, R_DNAME, ge - gs, "대표이사 직속", C_DUTY, side=THIN, bottom=THIN)
            dc = ws.cell(
                row=R_DCNT,
                column=cen,
                value="=SUM(%s)" % (",".join(allcells) if allcells else "0"),
            )
        else:
            merge_name(ws, gs, R_DNAME, ge - gs, damdang, C_DAMD, side=MED)
            merge_name(ws, gs, R_DLEAD, ge - gs, dleads.get(damdang, ""), C_LEAD, side=MED)
            box(ws, gs, R_DNAME, ge - 1, R_DLEAD, MED)
            dc = ws.cell(
                row=R_DCNT,
                column=cen,
                value="=SUM(COUNTA(%s%d),%s)"
                % (GL(gs), R_DLEAD, ",".join(allcells) if allcells else "0"),
            )
        dc.font = F(True)
        dc.alignment = ALn("left", False)
        damd_cells.append("%s%d" % (GL(cen), R_DCNT))
        centers_xy.append((cen, ceo_d))
    allc = [c for c, _ in centers_xy]
    bw = max(15, (used_end - START_COL) // 4)
    pc = (START_COL + used_end) // 2
    b1 = max(START_COL + 1, pc - bw // 2)
    b2 = b1 + bw - 1
    bc = (b1 + b2) // 2
    for row, txt, color in [
        (R_BOARD, "이사회", C_BOARD),
        (R_CEO, "대표이사", C_DAMD),
        (R_CEONM, ceo_name, C_LEAD),
    ]:
        ws.merge_cells(start_row=row, start_column=b1, end_row=row, end_column=b2)
        c = ws.cell(row=row, column=b1, value=txt)
        c.font = F(True)
        c.fill = FILL(color)
        c.alignment = ALn()
        box(ws, b1, row, b2, row, MED)
    tl = max(1, b1 - 4)
    ws.merge_cells(start_row=R_CEO, start_column=tl, end_row=R_CEO, end_column=b1 - 1)
    t = ws.cell(row=R_CEO, column=tl, value="=SUM(%s)" % ",".join(damd_cells))
    t.font = F(True)
    t.alignment = ALn("right", False)
    drops = [c for c, _ in centers_xy] + [bc]
    busL, busR = min(drops), max(drops)
    vline(ws, bc, R_CEONM + 1, R_BUS - 1, MED)
    hline(ws, busL, busR - 1, R_BUS, MED)
    for cen, _ in centers_xy:
        vline(ws, cen, R_BUS, R_DNAME - 1, MED)
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 8
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_margins.left = ws.page_margins.right = ws.page_margins.top = ws.page_margins.bottom = 0
    ws.print_area = "A1:%s%d" % (GL(used_end), last_row + 1)
    total_ref = "'%s'!%s%d" % (ws.title, GL(tl), R_CEO)
    return dict(
        title=ws.title,
        total_ref=total_ref,
        total_col=tl,
        total_row=R_CEO,
        used_end=used_end,
        last_row=last_row,
        headcount=len(
            [
                p
                for g in groups
                for c in g[1].values()
                for ln in c["lanes"].values()
                for ppl in list(ln["bands"].values())
                + [ln["direct"]]
                for p in (ppl if isinstance(ppl, list) else [])
            ]
        ),
    )


def printed_font(used_end, last):
    cw = used_end * COL_PX
    rh = min(ROW_MAX, max(ROW_MIN, 0.75 * ASPECT * cw / last))
    ch = last * rh / 0.75
    scale = min(PAGE_W_PX / cw, PAGE_H_PX / ch)
    return 0.6 * rh * scale, scale, rh


def pick_slots(groups, ceo_direct):
    global NUM_SLOTS
    best = (-1.0, NUM_SLOTS)
    trace = []
    for ns in SLOT_CANDIDATES:
        NUM_SLOTS = ns
        r = plan(groups, ceo_direct)
        last, used_end = r[4], r[6]
        pf, _, _ = printed_font(used_end, last)
        trace.append((ns, used_end, last, round(pf, 2)))
        if pf > best[0] + 1e-6:
            best = (pf, ns)
    NUM_SLOTS = best[1]
    print("  슬롯탐색:", trace, "→", best[1])
    return best[1]


def count_by_role(people):
    """직책별 인원 집계 (총괄 시트용)"""
    roles = dict(대표=0, 담당=0, 센터장=0, 본부실장=0, 사업부팀장=0, 팀원=0)
    for p in people:
        t = p["title"]
        if "대표이사" in t or t == "대표":
            roles["대표"] += 1
        elif "담당" in t and "팀" not in t:
            roles["담당"] += 1
        elif "센터장" in t:
            roles["센터장"] += 1
        elif any(x in t for x in ("본부장", "실장")):
            roles["본부실장"] += 1
        elif any(x in t for x in ("사업부장", "팀장")):
            roles["사업부팀장"] += 1
        elif "팀원" in t or t == "":
            roles["팀원"] += 1
        else:
            roles["팀원"] += 1
    return roles


def render_summary(wb, people, sheet_metas):
    """총괄(더미) — 조직도 3시트 총원 교차 참조 + 직책별 인원"""
    ws = wb.create_sheet("총괄(더미)", 0)
    roles = count_by_role(people)
    total_people = len(people)

    ws.cell(row=3, column=26, value="⊙ 직위/직책별 인원").font = F(True)
    ws.cell(row=4, column=26, value="직위")
    for col, label in [(28, "사장"), (30, "부사장"), (32, "전무"), (34, "상무"), (36, "이사")]:
        ws.cell(row=4, column=col, value=label)
    ws.cell(row=4, column=38, value="계")

    ws.cell(row=5, column=2, value=BASE_DATE).font = F(False)
    ws.cell(row=5, column=28, value=1)
    ws.cell(row=5, column=38, value="=SUM(AB5:AK5)")

    ws.cell(row=7, column=26, value="직책")
    role_cols = [
        (28, "대표", roles["대표"]),
        (31, "담당", roles["담당"]),
        (34, "센터장", roles["센터장"]),
        (37, "본부/실장", roles["본부실장"]),
        (40, "사업부/팀장", roles["사업부팀장"]),
        (43, "팀원", roles["팀원"]),
    ]
    for col, label, _ in role_cols:
        ws.cell(row=7, column=col, value=label)
    ws.cell(row=7, column=46, value="총계")
    ws.cell(row=8, column=26, value="계")
    for col, _, cnt in role_cols:
        ws.cell(row=8, column=col, value=cnt)
    ws.cell(row=8, column=46, value=total_people)

    ws.cell(row=9, column=5, value="조직도")
    ws.cell(row=9, column=8, value="인력현황")
    ws.cell(row=9, column=26, value="비율(%)")
    for col in (28, 31, 34, 37, 40, 43):
        ws.cell(row=9, column=col, value="=%s%d/$AT$8" % (GL(col), 8))

    summary_rows = [
        (10, "사업,마케팅"),
        (11, "기술전략, AI/DX"),
        (12, "지원/재무전략 등"),
    ]
    for i, (row, label) in enumerate(summary_rows):
        if i < len(sheet_metas):
            ws.cell(row=row, column=5, value="=%s" % sheet_metas[i]["total_ref"])
        ws.cell(row=row, column=6, value=label)

    ws.cell(row=18, column=3, value="합계")
    if sheet_metas:
        refs = ",".join("'%s'!%s%d" % (m["title"], GL(m["total_col"]), m["total_row"]) for m in sheet_metas)
        ws.cell(row=18, column=5, value="=SUM(%s)" % refs)
    ws.cell(row=18, column=8, value=total_people)

    for r in range(1, 20):
        ws.row_dimensions[r].height = 26.2
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 8
    return ws


def generate_org_sheet(wb, people, config, ceo_name):
    """단일 조직도 시트 생성 → 메타데이터 반환"""
    global NUM_SLOTS, HAS_CENTER, ROW_H, FSZ
    title = config["title"]
    ceo_direct = config["ceo_direct"]
    dleads = {}
    groups = []
    for d in config["damdang"]:
        dl, cs, direct = build(people, d)
        dleads[d] = dl
        groups.append((d, cs, direct))
    print("[%s] 담당 %d개" % (title, len(groups)))
    pick_slots(groups, ceo_direct)
    slot_row, dlab, drow, dmr, last, layout, used_end, dir_blocks = plan(
        groups, ceo_direct
    )
    ws = wb.create_sheet(title)
    meta = render_org_sheet(
        ws,
        groups,
        dleads,
        ceo_direct,
        ceo_name,
        slot_row,
        dlab,
        drow,
        dmr,
        last,
        layout,
        used_end,
        dir_blocks,
    )
    print(
        "  → cols=%d rows=%d slots=%d ROW_H=%.1f FSZ=%d"
        % (used_end, last, NUM_SLOTS, ROW_H, FSZ)
    )
    return meta


def main(raw_path=None, out_path=None):
    raw_path = raw_path or RAW_PATH
    out_path = out_path or OUT_PATH
    people = load(raw_path)
    ceo_name = find_ceo_name(people)
    print("raw: %d명, CEO: %s" % (len(people), ceo_name))

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    sheet_metas = []
    for config in SHEET_CONFIG:
        meta = generate_org_sheet(wb, people, config, ceo_name)
        sheet_metas.append(meta)

    render_summary(wb, people, sheet_metas)
    wb.save(out_path)
    print("\n저장:", out_path)
    print("시트:", wb.sheetnames)
    return out_path


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser(description="조직도 4시트 자동 생성")
    ap.add_argument("--raw", default=RAW_PATH, help="raw xlsx 경로")
    ap.add_argument("--out", default=OUT_PATH, help="출력 xlsx 경로")
    args = ap.parse_args()
    main(args.raw, args.out)
