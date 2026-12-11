# -*- coding: utf-8 -*-
"""生成《网文剧情构建工作表.xlsx》——配合 wangwen-plot-skeleton skill 使用的可填写操作台。

用法：
    python new_workbook.py --out "我的书-剧情工作表.xlsx" --title "我的书"
    python new_workbook.py --out out.xlsx --title 书名 --units 3   # 预生成3张单元表

依赖：openpyxl（无其他要求）。
"""
import argparse
import os
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

C_TITLE = PatternFill("solid", fgColor="1F3864")
C_HEAD = PatternFill("solid", fgColor="2E75B6")
C_STEP = PatternFill("solid", fgColor="C00000")
C_SEC = PatternFill("solid", fgColor="ED7D31")
C_FILL = PatternFill("solid", fgColor="FFF2CC")
C_NOTE = PatternFill("solid", fgColor="F2F2F2")

F_TITLE = Font(name="微软雅黑", size=14, bold=True, color="FFFFFF")
F_HEAD = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
F_SEC = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
F_B = Font(name="微软雅黑", size=10, bold=True)
F_N = Font(name="微软雅黑", size=10)
F_S = Font(name="微软雅黑", size=9, color="595959")

thin = Side(style="thin", color="BFBFBF")
BD = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")
CTR = Alignment(horizontal="center", vertical="center", wrap_text=True)

SEVEN_STEPS = [
    ("①", "起 / 铺垫·安全感",
     "·主角当前等级阶层 + 下一级能拥有什么\n·潜力：还缺哪些条件才能升级\n·底牌预告（后续【转】要用的牌）\n"
     "·一个小事件：小装一次/侧面吹逼格，不露全底\n·新地图/新配角入场，为下阶段人脉网准备\n·写出后续事件的开端征兆/伏笔",
     "☐安全感建立\n☐望远镜递出"),
    ("②", "起 / 铺垫·信息差",
     "·反派出场，明里暗里点出冲突可能\n·强调他不知道主角牛逼（爽点主要来源）\n·不知道的【可信理由】（情报途径/偏见/刚愎）\n"
     "·抬反派逼格与资源（回头给主角做嫁衣）\n·拉开反派关系网：小弟-中层-BOSS-更高层\n·用一个事件/台词让反派惹人厌\n·埋长线：期待高层反派也被搞定",
     "☐反派不降智\n☐主角不比反派讨人厌"),
    ("③", "承 / 铺垫+小爽",
     "·主角(或手下)与反派势力产生摩擦\n·主角绝不吃亏（可虚晃一枪：看着亏其实赚）\n·反派反应一定是「觉得自己行了」\n"
     "·吃亏只落在不亲近的配角身上，再传给主角\n·说清双方为什么持续冲突（动机）\n·牛刀初试：露一点底牌，不全露\n·反派在别处取得成效，引而不发攒情绪",
     "☐不吃亏 + 被轻视\n同时成立"),
    ("④", "承 / 铺垫·拉期待",
     "·中立+友方的「不看好」（差异化：有人信但被身边人骂）\n·负面情绪角色要多、地位要高\n·不看好落在等级/实力差距上\n"
     "·反派影响在人脉网传开，再展示一遍层级\n·写清主角此刻在做什么（提升实力→安全感）\n·顺手铺下一单元：新地图/新人脉/伏笔\n·为【转】加戏剧性的伏笔可插在①~④任意位置",
     "☐新信息集中在前半段\n☐铺垫快·准·狠"),
    ("⑤", "转 / 转折·大爽点爆发",
     "·压力给到极致（倒计时/退路全断）\n·反派出手前的自信写足（越自信反转越爽）\n·信息差逐层释放：底牌A→被压→底牌B→最后底牌→秘闻C必杀\n"
     "·每次情绪转折配一圈角色反应（质疑-不信-震惊）\n·回合制打牌：次要到重要，最终王炸\n·细节：物理反馈/声光/碰撞/感官\n·写清解决过程（爱看不嫌多）",
     "☐用金手指相关度最高方式\n☐瞬间完成 or 阶段完成"),
    ("⑥", "合 / 爽点延伸·震惊",
     "·当场一圈先震惊：龙套→配角→重要角色，从低到高\n·消息传开第二轮：旧角色/反派后台/上司\n·第三轮：新区域新人物（为后续铺垫）\n"
     "·高位者震惊分量最重，别省\n·每个震惊都要有「为什么」的逻辑支撑\n·暧昧对象看法变化 / 感情递进\n·「打了小的来老的」把震惊传给上级\n·用收获再解决小麻烦，继续震惊",
     "☐阶层≥3层 阵营≥2方\n☐比例给足不藏"),
    ("⑦", "合 / 爽点延伸·收获",
     "·基础收获：最初想要的必须到手（兑现承诺）\n·超额收获：意料之外的横财（目的要明确）\n·清点收获：一样样讲明白，拉长满足\n"
     "·阐发收获：这玩意多牛逼/能在哪起大用\n·收获也可给手下/朋友/暧昧对象（势力变强）\n·对比步骤①：单元开始 vs 现在的等级阶层\n·地位资源提升→能做以前做不了的事",
     "☐四连齐全\n☐对比已写"),
]

PRE_ROWS = [
    ("本单元要解决的主要冲突（一句话）", "自证清白 / 通过考核 / 端掉据点"),
    ("主角动机（赌注+风险）", "不做的代价 / 做了能拿到 / 退路已堵死"),
    ("阻碍方及其动机", "可以是人、天灾、案件、规则；动机要和主角一样充分"),
    ("大爽点（1级：金手指直接相关）", "★先填这格！后面铺垫全为它服务"),
    ("小爽点 a / b / c（不与大爽点重样）", "2级3级来源：副金手指、资源人脉地位"),
    ("本单元情绪折线形状", "☐标准V ☐复合W ☐平缓铺垫 ☐连续爽点"),
    ("本单元抛出的钩子 / 回收的钩子", "对应 4-期待感台账 的编号"),
]

TOOLS = [
    ("递望远镜", "强行塞给读者「终点」的部分信息，让他猜但不给全貌，间隔多次递"),
    ("信息差", "读者知道主角牛、配角不知道 → 期待露馅时刻"),
    ("能力前置", "提前拿到克制敌人的装备/技能，同伴不知情还「保护他」"),
    ("倒计时", "闪灯/定时炸弹(短)、三年之约(长)；必须与主线相关、结束爆发高潮、关系生死"),
    ("目标-阻碍-达成", "拉大起点与终点差距（废物→大比冠军；小督察→邪神子嗣）"),
    ("预设信息", "用读者熟知的词/事件瞬间完成铺垫（大郎喝药、塌房雪藏）"),
    ("卡点", "情绪积累到一定程度卡住断章：过短没张力，过长没起伏"),
    ("虚晃一枪", "先给「不会发生」的预期让读者放松，再让意外砸下来"),
    ("矛盾冲突", "开启冲突 / 将要发生冲突（读者知道爆点在哪，期待演变）"),
    ("危机", "配角危机（无敌文常用）/ 主角危机（大奉式开局，慎用易劝退）"),
    ("好奇心", "身世、神秘村落、创意脑洞、升级方式本身让人好奇"),
    ("向往思维", "读者想体验的人生：钱、美女、国运、游戏里牛逼"),
    ("引诱性", "加猛料强拉好奇（夸张转折、连续挖坑）；过度则显拖沓"),
    ("系统推动", "签到/选择/N倍返还——机制天然生成期待（无效系统不如删）"),
]

KNIVES = [
    "刚获得便又失去的希望", "至死未解开的误会", "找不到道歉对象的愧疚", "只差一点就能避免的错过",
    "一直被当成谎言的坦诚", "至死无人知晓的牺牲", "对方眼中不值一提的重大付出", "说出口也已没用的真相",
    "怎么选都是错的抉择", "很久之后才知道失去什么", "始终牢记的人早忘了自己", "初衷即欺骗的情谊",
    "看似有希望其实没有", "达成时早已不在意的愿望", "两人约定只有一人记得", "誓言只有一人遵守",
    "只差一步就能挽回", "满腔怨怒却找不到负责对象", "不懂真正代价的交换", "无能为力的渐行渐远",
    "情愿自我欺骗也不正视的真相", "身处热闹的极端孤独", "因为再无期待而释然", "不得不接受的结果",
    "无论如何得不到认可的努力", "都没等到对方的道歉", "走到终点才发现路一开始选错了",
    "见过光明后继续忍受黑暗", "无法修复的脆弱平衡", "被误解嫌弃的善意",
    "为对方好却不知对方真正要什么", "痛苦在对方眼中是笑话", "发现没人真的站在自己这边",
    "善意欺骗造成更严重后果", "爱恋与怨恨的基础一开始就不存在",
]


def setup(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def title(ws, text, span, row=1):
    ws.cell(row=row, column=1, value=text)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    c = ws.cell(row=row, column=1)
    c.fill, c.font, c.alignment = C_TITLE, F_TITLE, CTR
    ws.row_dimensions[row].height = 30


def sec(ws, row, text, span, fill=C_SEC):
    ws.cell(row=row, column=1, value=text)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    c = ws.cell(row=row, column=1)
    c.fill, c.font, c.alignment = fill, F_SEC, WRAP
    ws.row_dimensions[row].height = 22


def head(ws, row, vals):
    for i, v in enumerate(vals, start=1):
        c = ws.cell(row=row, column=i, value=v)
        c.fill, c.font, c.alignment, c.border = C_HEAD, F_HEAD, CTR, BD
    ws.row_dimensions[row].height = 20


def line(ws, row, label, note="", h=34):
    a = ws.cell(row=row, column=1, value=label)
    a.font, a.alignment, a.border, a.fill = F_B, WRAP, BD, C_NOTE
    b = ws.cell(row=row, column=2)
    b.border, b.alignment, b.fill = BD, WRAP, C_FILL
    c = ws.cell(row=row, column=3, value=note)
    c.font, c.alignment, c.border = F_S, WRAP, BD
    ws.row_dimensions[row].height = h


def build_unit_sheet(wb, name, book_title):
    ws = wb.create_sheet(name)
    setup(ws, [8, 26, 52, 40, 14])
    title(ws, f"单元故事七步填空表 · {book_title}（一个单元复制一张）", 5)
    r = 2
    sec(ws, r, "单元编号：______  预计字数：______  主线/支线：______  在卷中承担的任务：______", 5, C_HEAD)
    r += 1
    sec(ws, r, "0. 动笔前先定这几样（先射箭）", 5)
    r += 1
    for lab, note in PRE_ROWS:
        ws.cell(row=r, column=1, value="0").fill = C_SEC
        ws.cell(row=r, column=1).font = F_SEC
        ws.cell(row=r, column=1).alignment = CTR
        a = ws.cell(row=r, column=3, value=lab)
        a.font, a.fill = F_B, C_NOTE
        ws.cell(row=r, column=4).fill = C_FILL
        c = ws.cell(row=r, column=5, value=note)
        c.font = F_S
        for col in range(1, 6):
            cc = ws.cell(row=r, column=col)
            cc.border, cc.alignment = BD, WRAP
        ws.row_dimensions[r].height = 30
        r += 1
    head(ws, r, ["步骤", "起承转合 / 内容属性", "必须展示的信息点（照抄即可）", "本单元具体内容【填】", "自检"])
    r += 1
    for s, qc, info, chk in SEVEN_STEPS:
        ws.cell(row=r, column=1, value=s).fill = C_STEP
        ws.cell(row=r, column=1).font = F_SEC
        ws.cell(row=r, column=1).alignment = CTR
        a = ws.cell(row=r, column=2, value=qc)
        a.font, a.fill, a.alignment = F_B, C_NOTE, WRAP
        b = ws.cell(row=r, column=3, value=info)
        b.font, b.fill, b.alignment = F_S, C_NOTE, WRAP
        ws.cell(row=r, column=4).fill = C_FILL
        d = ws.cell(row=r, column=5, value=chk)
        d.font, d.alignment = F_S, WRAP
        for col in range(1, 6):
            ws.cell(row=r, column=col).border = BD
        ws.row_dimensions[r].height = 128
        r += 1
    sec(ws, r, "过渡到下一循环（承前启后三件套）", 5)
    r += 1
    for lab in [
        "① 趁收获的喜悦讲主角如何升级 + 展望下一级",
        "② 完善接下来行事动机的逻辑（去新地图打新敌人的理由）",
        "③ 沿前文铺垫与伏笔，构建新的人脉关系网",
    ]:
        ws.cell(row=r, column=3, value=lab).font = F_B
        ws.cell(row=r, column=4).fill = C_FILL
        for col in range(1, 6):
            ws.cell(row=r, column=col).border = BD
            ws.cell(row=r, column=col).alignment = WRAP
        ws.row_dimensions[r].height = 26
        r += 1
    sec(ws, r, "→ 开启下一轮循环（回到步骤①，等级/阶层已上台阶）", 5, C_HEAD)
    return ws


def build(path, book_title, units):
    wb = Workbook()

    ws = wb.active
    ws.title = "0-使用说明"
    setup(ws, [22, 60, 46])
    title(ws, f"网文剧情构建工作表 · {book_title}", 3)
    r = 3
    for a, b, c in [
        ("定位", "SKILL.md 与 references 是方法论；本表是往里面填内容的操作台。", "先读骨架，再填表"),
        ("填写顺序", "1-地基 → 2-卷纲 → 3-单元七步 → 4-期待感台账 → 5-情绪折线 → 6-章纲 → 8-总检", "黄色格子＝必须填"),
        ("核心原则1", "先射箭后画靶：先定大爽点，再逆推铺垫。", "步骤⑤先填，再回头填①~④"),
        ("核心原则2", "读者要么在期待，要么在满足期待，两者都不是就删。", "每章都要能回答"),
        ("核心原则3", "铺垫＝欠情绪，爽点＝还情绪。欠得深还得足才爽。", "情绪折线画在纸上"),
        ("硬性标准", "任何时刻至少 2 条长线期待 + 1 条短线期待。", "见 4-期待感台账"),
        ("复用方式", "每写一个单元，复制一张「单元七步」表重填。", "已预生成 %d 张" % units),
        ("提醒", "套路是兜底工具不是镣铐；有灵感先写完再用本表优化。", "素材不够就去拆书"),
    ]:
        line(ws, r, a, b, 32)
        cc = ws.cell(row=r, column=3, value=c)
        cc.font, cc.alignment, cc.border = F_S, WRAP, BD
        ws.cell(row=r, column=2).fill = C_NOTE
        r += 1

    ws = wb.create_sheet("1-地基")
    setup(ws, [24, 62, 44])
    title(ws, "第一层 · 地基（全书一次填，之后只微调）", 3)
    r = 3
    sec(ws, r, "1.1 卖点 / 核心梗 —— 读者为什么点进来", 3)
    r += 1
    for lab, note in [
        ("卖点（书名/简介/开头必须反复兑现）", "淡化卖点＝断崖式下跌"),
        ("一句话核心梗", "一个__的主角，在__的世界，靠__不断__"),
        ("核心梗里的【欲望】", "读者想看到什么被满足"),
        ("核心梗里的【恐惧】", "读者想看到什么被避免/被惩罚"),
        ("欲望与恐惧是否全书同时存在", "☐是 ☐否（否→回去改）"),
    ]:
        line(ws, r, lab, note, 34)
        r += 1
    sec(ws, r, "1.2 金手指（六问自检）", 3)
    r += 1
    for lab, note in [
        ("主金手指是什么", ""),
        ("它能做的所有事（爽点原料库）", "列 5 条以上：1. 2. 3. 4. 5."),
        ("副金手指 / 第二作用 / 衍生物", "支线大爽点来源，勿连续重复"),
        ("可累积资源（人脉/地位/金钱/道具/名声）", "3级爽点来源"),
        ("① 是否凸显与众不同", "☐是 ☐否"),
        ("② 是否能持续协助（有升级空间）", "☐是 ☐否"),
        ("③ 与世界观是否紧密联系且有反差", "☐是 ☐否 例：一笑就死的世界×讲相声"),
        ("④ 是否具备唯一性（此情境只有主角行）", "☐是 ☐否"),
        ("⑤ 是否会喧宾夺主替主角做决定", "☐不会 ☐会→改"),
        ("⑥ 资源翻百倍千倍后还能影响主要矛盾吗", "☐能 ☐不能→崩盘隐患"),
    ]:
        line(ws, r, lab, note, 32)
        r += 1
    sec(ws, r, "1.3 矛盾网（主角该干什么的永动机）", 3)
    r += 1
    for lab, note in [
        ("底层定律（让冲突自动发生的一句话）", "例：吃人——不是你吞我就是我吞你"),
        ("L1 顶层势力", "神灵/皇室/霸主宗门"),
        ("L2 上层势力", "大国/正神教会/大宗"),
        ("L3 中层势力", "组织/家族/分堂"),
        ("L4 底层势力", "小团体/村镇/散户"),
        ("每层内部的平行阵营矛盾", "谁和谁不对付，为什么"),
        ("纵向辐射（上层意志如何影响下层）", "高位者博弈决定全书大矛盾"),
        ("主角入网点位 / 终点", "从哪层进入，走到哪层、解决哪个总矛盾"),
        ("锦上添花设定（可删清单）", "无法用事件演绎的设定→审视删除"),
    ]:
        line(ws, r, lab, note, 32)
        r += 1
    sec(ws, r, "1.4 主线与分卷", 3)
    r += 1
    for lab, note in [
        ("主线（一路升级装逼的合理路线）", "升级理由多为生存危机；装逼路线靠矛盾网"),
        ("卷1 主要矛盾（卷末必须解决）", ""),
        ("卷2 主要矛盾", "卷1的次要矛盾升格为卷2主要矛盾"),
        ("卷3 主要矛盾", ""),
        ("各卷遗留的次要矛盾清单", "时时有矛盾、事事有矛盾"),
    ]:
        line(ws, r, lab, note, 34)
        r += 1

    ws = wb.create_sheet("2-卷纲三幕式")
    setup(ws, [22, 58, 44])
    title(ws, "第二层 · 卷级骨架（一卷填一次）", 3)
    r = 3
    sec(ws, r, "2.1 本卷任务卡", 3)
    r += 1
    for lab, note in [
        ("卷名 / 地图", ""),
        ("本卷主要矛盾", "解决它＝换卷/换地图"),
        ("本卷大高潮（最爽一幕，一句话）", "高潮逆推法的起点"),
        ("主角起点状态 → 终点状态", "价值改变：身份/地位/力量/认知"),
        ("本卷埋伏笔①②③（给下卷或全书）", "大高潮要用到的牌，提前发"),
        ("本卷长线期待（≥2条）", "填入 4-期待感台账"),
        ("本卷人物：主角势 / 反派势 / 中立势", "中立势＝情节助推剂 或 围观群体"),
    ]:
        line(ws, r, lab, note, 34)
        r += 1
    sec(ws, r, "2.2 三幕式落点", 3)
    r += 1
    head(ws, r, ["幕", "内容（填具体剧情）", "情绪 / 功能"])
    r += 1
    for a, b, c in [
        ("一幕：意外进入冒险世界", "一级冲突发生 + 埋伏笔①", "情绪上行"),
        ("一幕末", "解决过程中遭遇意外，二级冲突露头", "拐点下行"),
        ("二幕：人物成长①表达 ②斗争", "中间点＝走投无路（退路全断）+ 埋伏笔②", "下行中蓄力"),
        ("二幕：人物成长③克服", "二级冲突上行 → 小高潮（不解决核心冲突）", "上行→拐点"),
        ("二幕末意外", "例：得知小BOSS并非幕后主使 + 埋伏笔③", "再下行"),
        ("三幕：至暗时刻", "最终BOSS看似不可战胜 / 至亲受害", "情绪深谷"),
        ("三幕：大高潮", "用伏笔①②③解决；方式与人物成长相关", "三级冲突上行→顶点"),
        ("卷末：结局引申", "留一部分悬念吊到下卷（别一次填完）", "回落 + 新钩"),
    ]:
        for i, v in enumerate([a, b, c], start=1):
            cc = ws.cell(row=r, column=i, value=v)
            cc.border, cc.alignment = BD, WRAP
            cc.font = F_B if i == 1 else F_N
            if i == 2:
                cc.fill = C_FILL
        ws.row_dimensions[r].height = 32
        r += 1
    sec(ws, r, "2.3 大纲构建（两法任选其一为主）", 3)
    r += 1
    for lab, note in [
        ("A 计划-意外：目标A/计划1/意外1/新目标B/计划2(小高潮)/意外2/计划3(大高潮)",
         "每个计划成功80%失败20%；大高潮成功拉满甚至拉爆"),
        ("B 高潮逆推：最爽一幕 → 解构冲突 → 逆推小高潮 → 逆推最初冲突 → 反复修改",
         "最好全卷所有人都参与那一幕"),
    ]:
        line(ws, r, lab, note, 48)
        r += 1

    for i in range(1, max(1, units) + 1):
        build_unit_sheet(wb, f"3-单元七步-{i}" if units > 1 else "3-单元七步", book_title)

    ws = wb.create_sheet("4-期待感台账")
    setup(ws, [8, 10, 14, 40, 10, 30, 14, 34, 12])
    title(ws, "第四层 · 期待感台账（钩子台账 + 工具箱 + 阈值体检）", 9)
    r = 3
    sec(ws, r, "4.1 钩子台账 —— 任何时刻至少 2 长线 + 1 短线", 9)
    r += 1
    head(ws, r, ["ID", "类型", "抛钩位置", "期待内容（读者想看什么）", "强度1-10", "强化/撩拨点", "收钩位置", "收钩方式（必须一一对应）", "状态"])
    r += 1
    for i in range(1, 13):
        ws.cell(row=r, column=1, value=("L%d" % i if i <= 4 else "S%d" % (i - 4))).font = F_B
        for col in range(1, 10):
            c = ws.cell(row=r, column=col)
            c.border, c.alignment = BD, WRAP
            if col >= 3:
                c.fill = C_FILL
        ws.cell(row=r, column=2, value="长线" if i <= 4 else "短线").font = F_S
        ws.row_dimensions[r].height = 26
        r += 1
    sec(ws, r, "台账自检：☐抛收一一对应 ☐长线反复提醒 ☐短线现杀现宰 ☐同类不连续重复 ☐全部围绕核心卖点 ☐卷末留悬念·结局多填坑", 9, C_NOTE)
    r += 2
    sec(ws, r, "4.2 拉期待工具箱（每单元至少用 3 种）", 9)
    r += 1
    head(ws, r, ["工具", "用法要点", "", "", "本单元/本卷怎么用【填】", "", "", "", ""])
    r += 1
    for name, use in TOOLS:
        a = ws.cell(row=r, column=1, value=name)
        a.font, a.fill = F_B, C_NOTE
        b = ws.cell(row=r, column=2, value=use)
        b.font, b.alignment = F_S, WRAP
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        c = ws.cell(row=r, column=5)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
        c.fill = C_FILL
        for col in range(1, 10):
            ws.cell(row=r, column=col).border = BD
            ws.cell(row=r, column=col).alignment = WRAP
        ws.row_dimensions[r].height = 30
        r += 1
    r += 1
    sec(ws, r, "4.3 爽点阈值体检（每单元一次）", 9)
    r += 1
    for lab, note in [
        ("前文最近3次大爽点（方式/等级）", "①______ ②______ ③______"),
        ("本次大爽点是否超过前文阈值", "☐是 ☐否→换场地/换规模/换解决方式"),
        ("开头是否把阈值拉爆", "☐没有（留升级空间） ☐有→改"),
        ("起+承的小爽点是否与大爽点重样", "☐没重样 ☐重了→换副金手指/资源类"),
        ("铺垫-爽点排布公式", "铺垫1→a→铺垫2→b→铺垫3→c→铺垫4→A B C D E F G"),
    ]:
        a = ws.cell(row=r, column=1, value=lab)
        a.font, a.fill, a.alignment = F_B, C_NOTE, WRAP
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        b = ws.cell(row=r, column=4, value=note)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        b.font, b.fill, b.alignment = F_S, C_FILL, WRAP
        for col in range(1, 10):
            ws.cell(row=r, column=col).border = BD
        ws.row_dimensions[r].height = 30
        r += 1
    r += 1
    sec(ws, r, "4.4 对比清单（具体的对比＝具体的爽）", 9)
    r += 1
    for lab, note in [
        ("反派：越轻视/越自信/依仗越多", "→ 打脸越爽 / 怀疑人生越爽 / 被一人搞定越爽"),
        ("围观：越不看好 / 理由越理智充分", "→ 反差越大 / 震惊程度更高"),
        ("主角：装备技能越克制敌人", "→ 期待越大"),
        ("差距型：人下人 vs 人上人 / 人无我有 / 人有我优", "☐已补全对比的实际区别"),
    ]:
        a = ws.cell(row=r, column=1, value=lab)
        a.font, a.fill, a.alignment = F_B, C_NOTE, WRAP
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        b = ws.cell(row=r, column=5, value=note)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
        b.font, b.fill, b.alignment = F_S, C_FILL, WRAP
        for col in range(1, 10):
            ws.cell(row=r, column=col).border = BD
        ws.row_dimensions[r].height = 28
        r += 1

    ws = wb.create_sheet("5-情绪折线")
    setup(ws, [10, 22, 52, 40, 20])
    title(ws, "情绪折线填写 + 下行铁律（新人扑街第一杀手）", 5)
    r = 3
    sec(ws, r, "5.1 折线段（先画线再填事；相邻拐点感受必须截然相反）", 5)
    r += 1
    head(ws, r, ["段", "方向", "情绪对（填哪一对）", "本段剧情（一句话）", "由谁带动"])
    r += 1
    for s, d, e in [
        ("1", "上行", "紧张→放松 / 憋屈→痛快"),
        ("2", "拐点+下行", "顺遂→威胁 / 希望→打击"),
        ("3", "上行", "轻视→意外 / 嘲讽→小打脸"),
        ("4", "拐点+下行", "期待→落空 / 安全→危机"),
        ("5", "爽点爆发", "极致压抑→彻底释放"),
        ("6", "延伸上行", "震惊→崇拜 / 后悔→绝望"),
        ("7", "回落+新钩", "满足→新的渴望"),
    ]:
        for i, v in enumerate([s, d, e, "", "☐主角 ☐敌人 ☐天灾"], start=1):
            c = ws.cell(row=r, column=i, value=v)
            c.border, c.alignment = BD, WRAP
            c.font = F_B if i <= 2 else F_N
            if i == 4:
                c.fill = C_FILL
        ws.row_dimensions[r].height = 26
        r += 1
    r += 1
    sec(ws, r, "5.2 下行铁律（每章核对）", 5, C_STEP)
    r += 1
    for lab in [
        "① 功都是主角的，锅都是别人的（锅甚至不能是主角亲近朋友/暧昧对象的）",
        "② 锅首选「敌人太强/准备充足/主动抓机会」——击败强敌更爽，敌人降智是剧毒",
        "③ 冲突爆发时所有人都可被动，唯独主角必须相对主动（一定要露两手）",
        "④ 哪怕整体失败，主角要是败方MVP（尽力局）：每个小上行都由主角带动",
        "⑤ 压抑可以是「并未真正发生的事」：推演/假设/回忆/预言（伪下行，同样有效）",
        "⑥ 不虐主、不让主角踩陷阱触发警报惹麻烦；真吃亏只落在不亲近的配角身上",
        "⑦ 幅度由小到大、一浪高过一浪；上下行时间间隔大致相近",
        "⑧ 戏剧性＝去常态化、反常；别为「逻辑合理」牺牲戏剧张力",
    ]:
        ws.cell(row=r, column=2, value=lab).font = F_B
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        ws.cell(row=r, column=1, value="☐").alignment = CTR
        for col in range(1, 6):
            ws.cell(row=r, column=col).border = BD
            ws.cell(row=r, column=col).alignment = WRAP
        ws.row_dimensions[r].height = 26
        r += 1
    r += 1
    sec(ws, r, "5.3 情绪链条 → 反推铺垫（先射箭后画靶）", 5)
    r += 1
    head(ws, r, ["环", "情绪", "为什么会有这个情绪（逻辑支撑）", "→ 因此需要铺垫的内容", "填在哪个步骤"])
    r += 1
    for row_vals in [
        ("1", "震惊", "存在信息差，以为自己稳赢", "反派的错误信息来源", "②/④"),
        ("2", "不信邪", "性格刚愎自用", "用剧情台词体现性格", "②/④"),
        ("3", "彻底傻眼", "再碰一次发现错的真是自己", "给他一次「再试」的机会", "⑤"),
        ("4", "后悔", "曾数次能扼杀主角于摇篮", "那些机会是怎么来的", "③/④"),
        ("5", "侥幸求饶", "怕死且还有资源可逃命复仇", "他的资源与后手", "⑤"),
        ("6", "绝望", "主角看穿一切，先诛心再杀人", "主角早已布好的局", "⑤/⑥"),
    ]:
        for i, v in enumerate(row_vals, start=1):
            c = ws.cell(row=r, column=i, value=v)
            c.border, c.alignment = BD, WRAP
            c.font = F_B if i == 2 else F_N
            if i >= 3:
                c.fill = C_FILL
        ws.row_dimensions[r].height = 26
        r += 1

    ws = wb.create_sheet("6-章纲")
    setup(ws, [8, 16, 40, 16, 14, 26, 26, 16])
    title(ws, "第五层 · 章纲（把单元切成章，一行一章）", 8)
    r = 3
    sec(ws, r, "每章必须能回答：读者为什么翻下一页？答不上来→删或改", 8, C_NOTE)
    r += 1
    head(ws, r, ["章", "所属单元/步骤", "本章目的（一句话）", "抛/撩/收钩", "情绪方向+幅度", "本章信息量", "结尾卡点", "删掉主线是否受损"])
    r += 1
    for i in range(1, 21):
        ws.cell(row=r, column=1, value=i).alignment = CTR
        for col in range(1, 9):
            c = ws.cell(row=r, column=col)
            c.border, c.alignment, c.font = BD, WRAP, F_N
            if col >= 3:
                c.fill = C_FILL
        ws.row_dimensions[r].height = 28
        r += 1
    r += 1
    sec(ws, r, "章级自检：☐设定用事件演绎不用旁白堆 ☐对自己提问(走向/前因后果) ☐对读者提问(挑明核心矛盾) ☐无冗余重复铺垫", 8, C_NOTE)
    r += 1
    sec(ws, r, "十三要义：主角动机 / 对手动机 / 场景 / 时间 / 观众 / 镜头 / 前反应 / 后反应 / 层次 / 收获 / 发酵 / 余温 / 触发", 8, C_NOTE)

    ws = wb.create_sheet("7-开篇专用")
    setup(ws, [26, 60, 40])
    title(ws, "第六层 · 开篇专用卡（前 3~10 章）", 3)
    r = 3
    sec(ws, r, "三幕先想明白", 3)
    r += 1
    for lab, note in [
        ("第一幕：解决什么问题、装什么逼、拉起什么期待", ""),
        ("第二幕：主角怎么充分发挥优势让读者持续爽", "实力/人脉/资源/道具/潜力；并拉起对下卷乃至更远的期待"),
        ("第三幕：前两幕的经验+教训+收获结合，战胜最终敌人", "大爽；爽点为重，别过分纠结意外/转折"),
    ]:
        line(ws, r, lab, note, 34)
        r += 1
    sec(ws, r, "开篇九问（逐条打勾）", 3)
    r += 1
    for lab in [
        "☐ 开头是否直接就是切入点（不绕）",
        "☐ 拉起了什么期待",
        "☐ 埋下了什么伏笔",
        "☐ 有没有递出望远镜",
        "☐ 读者是否能预见爽点出现",
        "☐ 是否如期待般爆发爽点",
        "☐ 信息差是否展露",
        "☐ 是否多方面装逼",
        "☐ 阈值没有拉爆（给后续留升级空间）",
    ]:
        ws.cell(row=r, column=1, value=lab).font = F_B
        ws.cell(row=r, column=2).fill = C_FILL
        for col in range(1, 4):
            ws.cell(row=r, column=col).border = BD
            ws.cell(row=r, column=col).alignment = WRAP
        ws.row_dimensions[r].height = 26
        r += 1

    ws = wb.create_sheet("8-单元总检")
    setup(ws, [12, 70, 30])
    title(ws, "一页纸总检（写完一个单元逐条打勾，未过项回去改）", 3)
    r = 3
    for gname, items in [
        ("结构", [
            "☐ 有且只有一个主要冲突，本单元解决了它（或故意留一环给下单元）",
            "☐ 铺垫-转折-爽点齐全；只有大爽点前那次转折算真【转】",
            "☐ 起承转合四段都能指出对应章节",
            "☐ 每个事件都有「价值改变」且至少推进主线；没有的已删除",
            "☐ 新信息集中在前半段，后半段只做细化延伸",
        ]),
        ("情绪", [
            "☐ 情绪折线画过，相邻上/下拐点感受截然相反",
            "☐ 缺口挖得够深、还得够足，没有浅尝辄止的拉情绪",
            "☐ 下行全部合规（锅是别人的、主角主动、尽力局MVP）",
            "☐ 大爽点用了与金手指/核心梗最贴合的方式",
            "☐ 戏剧性够（去常态化、反常），没为逻辑牺牲张力",
        ]),
        ("期待", [
            "☐ 单元结束时仍持有 ≥2 长线 + ≥1 短线期待",
            "☐ 抛钩与收钩一一对应，没有「期待A用B回收」",
            "☐ 至少用了 3 种拉期待工具",
            "☐ 爽点阈值高于前文，方式不重样",
            "☐ 震惊分层≥3层、多阵营，每层情绪有逻辑支撑",
            "☐ 收获四连齐全，超额收获目的明确",
            "☐ 已埋下一单元伏笔，并提前想好下一单元的大爽点",
        ]),
        ("可读", [
            "☐ 铺垫快·准·狠，无冗长重复",
            "☐ 无旁白堆设定，设定都用事件演绎",
            "☐ 故事逻辑（非现实逻辑）说得过去",
            "☐ 结尾有卡点，读者有翻下一页的理由",
            "☐ 没有让读者费心费力看书（核心矛盾已挑明）",
        ]),
    ]:
        sec(ws, r, "%s（%d项）" % (gname, len(items)), 3, C_HEAD)
        r += 1
        for it in items:
            ws.cell(row=r, column=2, value=it).font = F_N
            ws.cell(row=r, column=1, value=gname).font = F_B
            ws.cell(row=r, column=3, value="☐过 / ☐改").font = F_S
            for col in range(1, 4):
                ws.cell(row=r, column=col).border = BD
                ws.cell(row=r, column=col).alignment = WRAP
            ws.row_dimensions[r].height = 24
            r += 1

    ws = wb.create_sheet("9-素材库")
    setup(ws, [22, 96])
    title(ws, "附录 · 素材库（填不出来时来翻）", 2)
    r = 3
    sec(ws, r, "拉情绪六件套（孙悟空大闹天宫范式）", 2)
    r += 1
    for a, b in [
        ("为什么做", "给行动加筹码，内驱力+外驱力（被羞辱 + 要保护猴孙）"),
        ("做什么", "要狠、烈度大、层次多级别高（砸蟠桃会→踢兜率宫→拳打凌霄殿）"),
        ("怎么做", "宣泄别一下结束，慢慢折磨（吃仙丹、吃蟠桃、吓神仙，一刀刀捅）"),
        ("场景", "与情绪拉反差、记忆错位（温馨年夜饭 vs 冷酷牢狱）"),
        ("道具/状况", "倒计时、生死时速增紧迫感（三天之内取你性命）"),
        ("共鸣", "这样做有什么意义（反抗与自由）"),
    ]:
        line(ws, r, a, b, 24)
        r += 1
    r += 1
    sec(ws, r, "代入感六法 + 人设", 2)
    r += 1
    for a, b in [
        ("① 行动逻辑合理", "做事动机站得住"),
        ("② 动机与经历统一", "欲望与背景契合"),
        ("③ 性格靠事例彰显", "不靠标签词，靠具体事件"),
        ("④ 内心矛盾与自我抗争", "价值观体现"),
        ("⑤ 角色间张力", "互补/吸引/抗拒，夸张而深刻"),
        ("⑥ 性格生活化", "从日常提炼共鸣点，拉近距离"),
        ("人设×期待感", "用「性格点导致剧情产生或结束」立人设，并递进铺垫"),
        ("配角显示弱点的时刻", "＝主角显示优点的时刻"),
        ("以主角的眼光看世界", "神仙打架不如写主角仰望的眼神与艳羡"),
    ]:
        line(ws, r, a, b, 24)
        r += 1
    r += 1
    sec(ws, r, "刀子清单（悲剧/发刀＝另一种情绪满足）", 2)
    r += 1
    for i, k in enumerate(KNIVES, start=1):
        ws.cell(row=r, column=1, value="刀%d" % i).font = F_B
        ws.cell(row=r, column=2, value=k).font = F_N
        for col in range(1, 3):
            ws.cell(row=r, column=col).border = BD
            ws.cell(row=r, column=col).alignment = WRAP
        ws.row_dimensions[r].height = 18
        r += 1
    r += 1
    sec(ws, r, "情绪词汇表", 2)
    r += 1
    ws.cell(row=r, column=2, value="快乐 悲伤 愤怒 惊讶 恐惧 厌恶 钦佩 崇拜 欣赏 娱乐 焦虑 敬畏 尴尬 厌倦 冷静 困惑 渴望 "
                                   "同理痛苦 着迷 嫉妒 兴奋 痛恨 有趣 怀旧 浪漫 满意 性欲 同情 满足").font = F_N
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.cell(row=r, column=1).alignment = WRAP
    ws.row_dimensions[r].height = 40

    outdir = os.path.dirname(os.path.abspath(path))
    if outdir:
        os.makedirs(outdir, exist_ok=True)
    wb.save(path)
    return path


def main():
    ap = argparse.ArgumentParser(description="生成网文剧情构建工作表 xlsx")
    ap.add_argument("--out", required=True, help="输出文件路径（.xlsx）")
    ap.add_argument("--title", default="新书", help="书名，写进表头")
    ap.add_argument("--units", type=int, default=1, help="预生成的单元七步表数量，默认 1")
    args = ap.parse_args()
    if not args.out.lower().endswith(".xlsx"):
        args.out += ".xlsx"
    p = build(args.out, args.title, max(1, min(args.units, 20)))
    print("已生成：%s" % p)
    from openpyxl import load_workbook

    names = load_workbook(p).sheetnames
    print("共 %d 张表：%s" % (len(names), " | ".join(names)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
