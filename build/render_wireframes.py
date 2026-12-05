# -*- coding: utf-8 -*-
"""Generate the two wireframe SVGs used in the deck (fictional UI only).

Run:  python build/render_wireframes.py
Output: wireframes/opportunity-pool.svg, wireframes/opportunity-detail.svg
"""
import pathlib

ROOT = pathlib.Path(__file__).resolve().parents[1]
OUT = ROOT / "wireframes"
FONT = "'Microsoft YaHei','PingFang SC','Noto Sans CJK SC',sans-serif"

INK = "#1b2733"; MUT = "#6b7a89"; LINE = "#d9d3c8"; PAPER = "#f6f4ef"
WHITE = "#ffffff"; BLUE = "#1f5c8b"; COP = "#b8742a"; CHIP = "#eef1f5"

STATE = {
    "待分配": "#8a94a0",
    "跟进中": "#1f5c8b",
    "匹配中": "#c98a1e",
    "待引荐": "#6f5aa8",
    "洽谈中": "#16706e",
    "已成交": "#2e7d5b",
    "已关闭": "#8a94a0",
}


def esc(t):
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def txt(x, y, s, size=15, color=INK, bold=False, anchor="start", opacity=1.0, ls=0):
    fw = "700" if bold else "400"
    return (f'<text x="{x}" y="{y}" font-family="{FONT}" font-size="{size}" font-weight="{fw}" '
            f'fill="{color}" text-anchor="{anchor}" opacity="{opacity}" letter-spacing="{ls}">{esc(s)}</text>')


def rect(x, y, w, h, fill=WHITE, stroke=LINE, r=6, sw=1, dash=None, op=1.0):
    d = f' stroke-dasharray="{dash}"' if dash else ""
    return (f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="{r}" fill="{fill}" '
            f'stroke="{stroke}" stroke-width="{sw}" opacity="{op}"{d}/>')


def line(x1, y1, x2, y2, color=LINE, sw=1, dash=None):
    d = f' stroke-dasharray="{dash}"' if dash else ""
    return f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="{color}" stroke-width="{sw}"{d}/>'


def chip(x, y, label, color, w=None, size=13):
    w = w or (len(label) * size * 1.05 + 20)
    h = size + 12
    return (rect(x, y, w, h, fill=color, stroke="none", r=h / 2)
            + txt(round(x + w / 2, 1), round(y + h / 2 + size * 0.36, 1), label, size, WHITE, True, "middle"))


def shell(active):
    s = rect(0, 0, 1200, 750, fill=PAPER, stroke="none", r=0)
    s += rect(0, 0, 1200, 52, fill=WHITE, stroke="none", r=0)
    s += line(0, 52, 1200, 52)
    for i, c in enumerate(["#e0645a", "#e0b04a", "#5aa06e"]):
        s += f'<circle cx="{26 + i * 20}" cy="26" r="6" fill="{c}"/>'
    s += txt(96, 32, "员工工作台  ·  商机池", 14, MUT)
    s += rect(1040, 14, 104, 26, fill=CHIP, stroke="none", r=13)
    s += txt(1092, 31, "商机经理", 12, MUT, True, "middle")
    s += rect(1136, 12, 30, 30, fill="#eaf0f6", stroke="none", r=15)
    s += txt(1151, 32, "陈", 13, BLUE, True, "middle")
    s += rect(0, 52, 168, 698, fill=WHITE, stroke="none", r=0)
    s += line(168, 52, 168, 750)
    s += txt(24, 92, "工作台", 12, MUT, False, "start", 0.9)
    menus = ["商机池", "会员", "资源能力库", "引荐记录", "洽谈室", "报表"]
    yy = 124
    for name in menus:
        on = (name == active)
        if on:
            s += rect(12, yy - 19, 144, 34, fill="#eaf0f6", stroke="none", r=6)
            s += rect(12, yy - 19, 3, 34, fill=BLUE, stroke="none", r=2)
        s += txt(30, yy + 4, name, 14, BLUE if on else MUT, on)
        yy += 44
    s += line(24, 400, 144, 400, "#e7e3da")
    s += txt(24, 428, "图例", 12, COP, True)
    s += rect(24, 442, 16, 12, fill=WHITE, stroke=MUT, r=3, dash="3 2")
    s += txt(48, 453, "虚线＝待复核", 11, MUT)
    s += rect(24, 466, 16, 12, fill="#fdf1ee", stroke="#c2543a", r=3)
    s += txt(48, 477, "红框＝有冲突", 11, MUT)
    return s


def pool_svg():
    s = shell("商机池")
    s += txt(192, 106, "商机池", 26, INK, True)
    s += txt(192, 132, "共 128 条 · 我负责 23 条 · 待复核 6 条", 13, MUT)
    s += rect(1006, 82, 92, 34, fill=WHITE, stroke=LINE, r=6)
    s += txt(1052, 104, "导出", 13, MUT, True, "middle")
    s += rect(1106, 82, 70, 34, fill=BLUE, stroke="none", r=6)
    s += txt(1141, 104, "新建", 13, WHITE, True, "middle")
    # filters
    s += rect(192, 150, 268, 34, fill=WHITE, stroke=LINE, r=6)
    s += txt(208, 172, "搜索商机编号 / 标题 / 需求方", 12, "#98a2ad")
    xs = 472
    for label, w in [("状态：全部", 116), ("来源：全部", 116), ("负责人：全部", 128), ("近 30 天", 108)]:
        s += rect(xs, 150, w, 34, fill=WHITE, stroke=LINE, r=6)
        s += txt(xs + 12, 172, label, 12, MUT)
        s += txt(xs + w - 18, 172, "v", 11, "#98a2ad")
        xs += w + 10
    s += txt(1176, 172, "重置", 12, BLUE, True, "end")
    # table header
    cols = [("商机编号", 150), ("标题", 262), ("需求方", 152), ("状态", 112), ("匹配候选数", 104), ("负责人", 92), ("更新时间", 112)]
    s += rect(192, 208, 984, 40, fill="#efece5", stroke="none", r=6)
    cx = 192
    for name, w in cols:
        s += txt(cx + 16, 233, name, 12, MUT, True)
        cx += w
    rows = [
        ("OP-2026-0188", "财务共享中心选型", "远岫新材", "待分配", "0", "—", "12-05 10:02", False),
        ("OP-2026-0187", "设备巡检数字化与备件看板", "青禾智造", "匹配中", "3", "陈默", "12-05 09:41", True),
        ("OP-2026-0186", "园区仓储自动化改造咨询", "澜石物流", "待引荐", "4", "林芷", "12-04 17:20", False),
        ("OP-2026-0185", "品牌出海内容与本地化", "木野文化", "跟进中", "0", "陈默", "12-04 11:08", False),
        ("OP-2026-0183", "产线能耗监测平台选型", "瑞和精密", "洽谈中", "2", "周颐", "12-03 15:52", False),
        ("OP-2026-0179", "园区食堂供应链数字化", "嘉禾餐饮", "已成交", "3", "林芷", "12-02 10:30", False),
        ("OP-2026-0176", "会员积分互通方案", "星桥零售", "已关闭", "1", "周颐", "12-01 09:12", False),
    ]
    y = 248
    for (no, title, org, st, cand, owner, upd, hi) in rows:
        s += rect(192, y, 984, 54, fill="#f3f7fb" if hi else WHITE, stroke="#e7e3da", r=0, sw=1)
        if hi:
            s += rect(192, y, 3, 54, fill=BLUE, stroke="none", r=0)
        cx = 192
        s += txt(cx + 16, y + 32, no, 12.5, BLUE if hi else INK, True)
        cx += 150
        s += txt(cx + 16, y + 32, title, 12.5, INK, hi)
        cx += 262
        s += txt(cx + 16, y + 32, org, 12.5, MUT)
        cx += 152
        s += chip(cx + 8, y + 14, st, STATE[st], w=78, size=11.5)
        cx += 112
        s += txt(cx + 16, y + 32, cand, 12.5, MUT, False, "start")
        cx += 104
        s += txt(cx + 16, y + 32, owner, 12.5, MUT)
        cx += 92
        s += txt(cx + 12, y + 32, upd, 12, MUT)
        y += 54
    s += line(192, y, 1176, y, "#e7e3da")
    s += txt(192, y + 26, "共 128 条 · 第 1 / 22 页", 12, MUT)
    s += rect(1050, y + 10, 30, 26, fill=WHITE, stroke=LINE, r=5)
    s += txt(1065, y + 28, "<", 12, MUT, True, "middle")
    s += rect(1084, y + 10, 30, 26, fill=BLUE, stroke="none", r=5)
    s += txt(1099, y + 28, "1", 12, WHITE, True, "middle")
    s += rect(1118, y + 10, 30, 26, fill=WHITE, stroke=LINE, r=5)
    s += txt(1133, y + 28, "2", 12, MUT, True, "middle")
    s += rect(1152, y + 10, 30, 26, fill=WHITE, stroke=LINE, r=5)
    s += txt(1167, y + 28, ">", 12, MUT, True, "middle")
    return svg_doc(s, "商机池列表页（虚构界面）")


def svg_doc(body, title):
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="1200" height="750" viewBox="0 0 1200 750">'
            f'<title>{esc(title)}</title>' + body + "</svg>\n")


def detail_svg():
    s = shell("商机池")
    s += txt(192, 88, "商机池  /  OP-2026-0187", 12, MUT)
    s += txt(192, 120, "设备巡检数字化与备件库存看板", 23, INK, True)
    s += chip(664, 100, "匹配中", STATE["匹配中"], w=76, size=12)
    s += txt(192, 146, "需求方 青禾智造  ·  来源 会员需求卡  ·  负责人 陈默  ·  更新 12-05 09:41", 12.5, MUT)
    s += rect(1010, 96, 96, 34, fill=WHITE, stroke=LINE, r=6)
    s += txt(1058, 118, "转员工撮合", 12, MUT, True, "middle")
    s += rect(1112, 96, 64, 34, fill=BLUE, stroke="none", r=6)
    s += txt(1144, 118, "推进状态", 12, WHITE, True, "middle")
    # tabs
    tabs = ["需求", "匹配候选", "引荐记录", "洽谈", "结案"]
    x = 192
    widths = [86, 118, 118, 86, 86]
    for name, w in zip(tabs, widths):
        on = (name == "匹配候选")
        s += txt(x + w / 2, 196, name, 13.5, BLUE if on else MUT, on, "middle")
        if on:
            s += rect(x + 18, 208, w - 36, 3, fill=BLUE, stroke="none", r=2)
        x += w
    s += line(192, 210, 1176, 210, "#e7e3da")
    # candidate cards
    cards = [
        ("睿川数据", "综合 92 · 能力卡 v3", "#2e7d5b", "推荐",
         "命中能力：设备巡检 / 备件库存 / 工业数据中台",
         "匹配理由：标签 3/3 命中，交付地域覆盖，近 12 个月同类结案 2 个", "", False),
        ("南岭云服", "综合 84 · 能力卡 v3", "#c98a1e", "备选",
         "命中能力：设备巡检 / 备件库存",
         "匹配理由：标签 2/3 命中，缺工业数据中台经验，交付排期至 3 月", "", False),
        ("恒芯物联", "综合 77 · 能力卡 v3", "#a8442a", "建议排除",
         "命中能力：设备巡检 / 备件库存",
         "匹配理由：标签命中，但冲突项优先，不得作为候选对外",
         "冲突提示：在服务需求方直接竞品，合同含排他条款（合规已确认）", True),
    ]
    y = 228
    for (name, sub, color, verdict, line1, line2, line3, conflict) in cards:
        s += rect(192, y, 660, 136, fill="#fdf6f4" if conflict else WHITE,
                  stroke="#c2543a" if conflict else "#e7e3da", r=8, sw=1.4 if conflict else 1,
                  dash="6 4" if conflict else None)
        s += rect(208, y + 18, 40, 40, fill="#eaf0f6", stroke="none", r=8)
        s += txt(228, y + 44, name[0], 15, BLUE, True, "middle")
        s += txt(260, y + 34, name, 15, INK, True)
        s += txt(260, y + 56, sub, 11.5, MUT)
        s += chip(748, y + 18, verdict, color, w=84, size=11.5)
        s += txt(208, y + 82, line1, 11.5, "#42505e")
        s += txt(208, y + 102, line2, 11.5, "#42505e")
        if line3:
            s += txt(208, y + 122, line3, 11.5, "#a8442a")
        y += 146
    # right review panel
    s += rect(872, 228, 304, 372, fill=WHITE, stroke="#e7e3da", r=8)
    s += txt(892, 258, "复核结论", 14, INK, True)
    s += txt(892, 278, "逐项复核后方可推进到待引荐", 11, MUT)
    for i, (label, on) in enumerate([("推荐 · 主推", True), ("备选 · 候补", False), ("排除 · 记录原因", False)]):
        yy = 300 + i * 34
        s += f'<circle cx="900" cy="{yy - 4}" r="7" fill="{WHITE}" stroke="{BLUE if on else MUT}" stroke-width="1.4"/>'
        if on:
            s += f'<circle cx="900" cy="{yy - 4}" r="3.4" fill="{BLUE}"/>'
        s += txt(918, yy, label, 12, INK if on else MUT)
    s += txt(892, 416, "复核备注（必填）", 11, COP, True)
    s += rect(892, 426, 264, 96, fill="#fbfaf7", stroke=LINE, r=6)
    s += txt(904, 450, "· 已核对能力卡 v3 与近 12 个月结案", 10.5, MUT)
    s += txt(904, 470, "· 恒芯物联存在利益冲突，原因已记录", 10.5, MUT)
    s += txt(904, 490, "· 主推睿川数据，备选南岭云服", 10.5, MUT)
    s += rect(892, 536, 264, 36, fill="#eef1f5", stroke="none", r=6)
    s += txt(1024, 559, "提交复核（进入引荐队列）", 12, BLUE, True, "middle")
    s += txt(892, 592, "复核人 陈默 · 12-05 10:12", 10.5, MUT)
    # bottom hint
    s += txt(192, 700, "提示：匹配候选数只表示系统给出的候选条数，不代表可成交质量；未复核的候选不得对外发送。", 11.5, MUT)
    return svg_doc(s, "商机详情页 · 匹配候选页签（虚构界面）")


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    (OUT / "opportunity-pool.svg").write_text(pool_svg(), encoding="utf-8")
    (OUT / "opportunity-detail.svg").write_text(detail_svg(), encoding="utf-8")
    print("wrote", (OUT / "opportunity-pool.svg").relative_to(ROOT))
    print("wrote", (OUT / "opportunity-detail.svg").relative_to(ROOT))


if __name__ == "__main__":
    main()