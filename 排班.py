# -*- coding: utf-8 -*-
"""
迎新排班程序

初步测试版，依旧基于队员空闲时间的安排值班表
====================================================
功能：
  1. 读取「空闲时间收集表」文件夹（内含「管理层/」和「队员/」两个子文件夹），
     识别每个人被涂成黄色的空闲时间段（黄色 = 空闲）。
  2. 按排班规则求解：
       - 每个时段 2 名管理层；上午 9:00-12:00 安排 3 名队员，下午 14:00-17:00 / 晚上各 2 名队员；
       - 8.30 为准备日，只写「管理层准备」，不排队员；正常排班从 8.31 开始；
       - 按值班总时长均衡（管理层、队员各自均衡），并支持个人时段偏好；
       - 每人每天最多 2 班；队员不够时用「管理层补足」占位，由负责人手动调整。
  3. 把结果写入 2026迎新值班表.xlsx（一人一格竖排，管理层在前）。
  4. 生成一份排班报告（排班报告.txt），列出每班安排、每人总班数和需手动处理的地方。

运行：
  python 排班.py
（默认读取本目录下的「空闲时间/管理层」和「空闲时间/队员」；也可在下方改配置。）

依赖：openpyxl（pip install openpyxl）
"""

import os
import sys
import glob
import datetime

import openpyxl

# ============================================================
# 可配置项（按实际情况修改）
# ============================================================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# 收集表根文件夹（里面应有「管理层」「队员」两个子文件夹）
INPUT_DIR = os.path.join(BASE_DIR, "空闲时间")
MGMT_DIR_NAME = "管理层"       # 管理层子文件夹名
MEMBER_DIR_NAME = "队员"       # 队员子文件夹名

# 输出文件
OUTPUT_FILE = os.path.join(BASE_DIR, "2026迎新值班表.xlsx")
REPORT_FILE = os.path.join(BASE_DIR, "排班报告.txt")
BACKUP = True                  # 写结果前是否自动备份原值班表

# 实际工作日（以收集到的时间表为准，与空闲表 B~I 列一一对应，不再顺延）
DATES = ["8.30", "8.31", "9.1", "9.2", "9.3", "9.4", "9.5", "9.6"]

# 三个时段（对应值班表里的时段名，与空闲表的上午/下午/晚上按位置对应）
SLOTS = ["9:00-12:00", "14:00-17:00", "18:00-19:00"]

# 各时段时长（小时）：上午 3、下午 3、晚上 1。
# 均衡时按「值班总时长」而非「班数」算，避免有人全是长班、有人全是短班。
SLOT_HOURS = [3, 3, 1]

# 截止日权重（小时）：一个人「最晚空闲日」每早一天 ≈ 相当于多记 3 小时优先度。
# 让「后面几天没空的人」早点排满，又不会像纯截止日排序那样把人排爆。
DEADLINE_WEIGHT = 3

MGMT_NEED = 2                 # 每个时段需要几名管理层
MEMBER_NEED = [3, 2, 2]       # 上午/下午/晚上 各需要几名队员（必需人数）
# 每人每天最多排几班（避免同一天连排太多）
MAX_PER_DAY = 2

# 准备日：这些日期只写「管理层准备」，不排队员、不参与值班时长统计。
PREP_DATES = ["8.30"]
PREP_MARK = "管理层准备"

# 个人时段偏好（软约束）：{姓名: {时段序号: 偏好值}}。
# 正数 = 尽量排到该时段，负数 = 尽量避开该时段（绝对值越大越强）。时段序号：0 上午、1 下午、2 晚上。
PERSON_SLOT_PREF = {
    "杨舒淇": {0: 3, 2: -3},   # 尽量早上、尽量不晚上
    "赵映舟": {1: 3},           # 尽量下午
}

MGMT_MARK = "（管理层）"        # 管理层名字后加的标记
SUPPLEMENT_MARK = "管理层补足"   # 队员不够时在队员格子里写的占位标记

# 手动调整：程序算完后，按这里覆盖某些格子（改完保存再运行即可保留，不会被覆盖）。
# 键 = (日期, 时段, 身份, 序号)，值 = 姓名（不含「管理层」后缀）。
#   身份：'mgmt' 或 'member'；序号从 0 起（0 = 该身份最上面一个格子）。
# 例：把 8.31 上午的第一个管理层换成「杨坤」。
MANUAL_OVERRIDES = {
}

# 空闲收集表模板里，姓名/学号/学院所在单元格
NAME_CELL = "J2"
ID_CELL = "K2"
COLLEGE_CELL = "L2"

# 空闲收集表里三个时段所在的行，以及 8 个日期所在的列
AVAIL_ROWS = [2, 4, 6]
AVAIL_COLS = ["B", "C", "D", "E", "F", "G", "H", "I"]

# ============================================================
# 数据读取
# ============================================================


def is_yellow(cell):
    """判断单元格是否被涂成黄色（黄色 = 空闲）。"""
    try:
        fill = cell.fill
        if fill is None or fill.patternType != "solid":
            return False
        fg = fill.start_color
        if fg is None or getattr(fg, "type", None) != "rgb":
            return False
        rgb = fg.rgb
        if not rgb or not isinstance(rgb, str):
            return False
        rgb = rgb.upper()
        if len(rgb) == 8:
            rgb = rgb[2:]          # 去掉 alpha 前缀 FF
        if len(rgb) != 6:
            return False
        r = int(rgb[0:2], 16)
        g = int(rgb[2:4], 16)
        b = int(rgb[4:6], 16)
        # 黄色：红绿都高、蓝很低
        return r >= 200 and g >= 200 and b <= 160
    except Exception:
        return False


def read_availability(path):
    """读取一份收集表，返回 dict：姓名/学号/学院/空闲集合{(日期序号,时段序号)}。"""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    name = ws[NAME_CELL].value
    sid = ws[ID_CELL].value
    college = ws[COLLEGE_CELL].value
    avail = set()
    for d, col in enumerate(AVAIL_COLS):
        for s, row in enumerate(AVAIL_ROWS):
            if is_yellow(ws["%s%d" % (col, row)]):
                avail.add((d, s))
    wb.close()
    if isinstance(name, str):
        name = name.strip()
    return {"name": name, "sid": sid, "college": college, "avail": avail}


def collect_people():
    """按文件夹收集所有人，返回 (管理层列表, 队员列表, 警告列表)。"""
    warnings = []
    result = {"管理层": [], "队员": []}
    for role, sub in [(MGMT_DIR_NAME, "管理层"), (MEMBER_DIR_NAME, "队员")]:
        d = os.path.join(INPUT_DIR, sub)
        if not os.path.isdir(d):
            warnings.append("找不到文件夹：%s（请确认存在 %s）" % (d, d))
            continue
        files = [f for f in glob.glob(os.path.join(d, "*.xlsx"))
                 if not os.path.basename(f).startswith("~$")]
        if not files:
            warnings.append("文件夹 %s 里没有任何 .xlsx 文件" % d)
        for f in files:
            info = read_availability(f)
            if not info["name"]:
                warnings.append("文件 %s 未填姓名（%s 单元格为空），已跳过" %
                                (os.path.basename(f), NAME_CELL))
                continue
            info["role"] = role
            result[role].append(info)
    return result["管理层"], result["队员"], warnings


# ============================================================
# 排班求解
# ============================================================


def _candidate_key(person, load, day_load, d, s):
    """排序键：综合「累计时长 + 截止日×权重 - 时段偏好」越小的越先排——
    既让后面没空的人早点排满、总时长大体平均，又能照顾个人时段偏好；再按当天班数、总空闲、名字排。"""
    avail = person["avail"]
    deadline = max((dd for dd, _ in avail), default=-1)
    pref = PERSON_SLOT_PREF.get(person["name"], {}).get(s, 0)
    return (load[person["name"]] + deadline * DEADLINE_WEIGHT - pref,
            day_load[(person["name"], d)], len(avail), person["name"])


def solve(mgmt, members):
    """求解排班。返回 (assignments, 处理说明, 每人总班数)。
    assignments[(日期序号,时段序号)] = {"mgmt": [名字...], "member": [名字...]}。
    """
    n_date = len(DATES)
    n_slot = len(SLOTS)
    prep_idx = set(DATES.index(x) for x in PREP_DATES if x in DATES)

    all_people = mgmt + members
    # 忽略准备日的空闲：准备日不排正常班，也就不计入时长/截止日
    for p in all_people:
        p["avail"] = {(d, s) for (d, s) in p["avail"] if d not in prep_idx}

    load = {p["name"]: 0 for p in all_people}          # 累计值班时长（小时）
    shift_count = {p["name"]: 0 for p in all_people}   # 累计班数
    day_load = {(p["name"], d): 0 for p in all_people for d in range(n_date)}
    notes = []

    # 按日期、时段顺序排（准备日单独处理）
    all_slots = [(d, s) for d in range(n_date) for s in range(n_slot)]

    assignments = {}

    def pick(people, need, d, s):
        """从 people 里挑 need 人：先挑空闲且当天未满的，不够再放宽，还不够则返回能挑到的全部。"""
        for limit_day in (True, False):
            pool = [p for p in people if (d, s) in p["avail"]]
            if limit_day:
                pool = [p for p in pool if day_load[(p["name"], d)] < MAX_PER_DAY]
            pool.sort(key=lambda p: _candidate_key(p, load, day_load, d, s))
            if len(pool) >= need:
                return pool[:need]
        # 空闲人数不足，返回所有空闲的（放宽同一天限制）
        pool = [p for p in people if (d, s) in p["avail"]]
        pool.sort(key=lambda p: _candidate_key(p, load, day_load, d, s))
        return pool

    for (d, s) in all_slots:
        # ---- 准备日：只写「管理层准备」，不排队员 ----
        if d in prep_idx:
            assignments[(d, s)] = {"mgmt": [PREP_MARK], "member": []}
            continue

        # ---- 管理层：2 名 ----
        chosen_mgmt = pick(mgmt, MGMT_NEED, d, s)
        if len(chosen_mgmt) < MGMT_NEED:
            # 空闲的管理层不足，强行安排（挑总班数最少的），并提示
            rest = [p for p in mgmt if p not in chosen_mgmt]
            rest.sort(key=lambda p: _candidate_key(p, load, day_load, d, s))
            forced = rest[:MGMT_NEED - len(chosen_mgmt)]
            chosen_mgmt += forced
            notes.append("%s %s 空闲的管理层不足，已强行安排：%s" %
                         (DATES[d], SLOTS[s],
                          "、".join(p["name"] for p in forced)))
        for p in chosen_mgmt:
            load[p["name"]] += SLOT_HOURS[s]
            shift_count[p["name"]] += 1
            day_load[(p["name"], d)] += 1

        # ---- 队员：按必需人数排 ----
        need_member = MEMBER_NEED[s]
        chosen_mem = pick(members, need_member, d, s)

        member_cells = []
        for p in chosen_mem:
            member_cells.append(p["name"])
            load[p["name"]] += SLOT_HOURS[s]
            shift_count[p["name"]] += 1
            day_load[(p["name"], d)] += 1
        # 队员不够：用「管理层补足」占位
        short = need_member - len(member_cells)
        if short > 0:
            member_cells += [SUPPLEMENT_MARK] * short
            notes.append("%s %s 队员不足 %d 人，已用「%s」占位，需手动安排" %
                         (DATES[d], SLOTS[s], short, SUPPLEMENT_MARK))

        assignments[(d, s)] = {
            "mgmt": [p["name"] + MGMT_MARK for p in chosen_mgmt],
            "member": member_cells,
        }

    # ---- 手动调整：覆盖指定格子（随后重算时长，保证报告一致）----
    known = {p["name"] for p in all_people}
    for (date_label, slot_label, role, idx), name in MANUAL_OVERRIDES.items():
        if date_label not in DATES or slot_label not in SLOTS or role not in ("mgmt", "member"):
            notes.append("手动调整无效（日期/时段/身份写错）：%s %s %s" %
                         (date_label, slot_label, role))
            continue
        if name not in known:
            notes.append("手动调整无效（查无此人）：%s %s %s -> %s" %
                         (date_label, slot_label, role, name))
            continue
        d = DATES.index(date_label)
        s = SLOTS.index(slot_label)
        cells = assignments[(d, s)][role]
        while len(cells) <= idx:
            cells.append(SUPPLEMENT_MARK if role == "member" else "")
        cells[idx] = name + MGMT_MARK if role == "mgmt" else name
        notes.append("手动调整：%s %s 第 %d 个%s 改为 %s" %
                     (date_label, slot_label, idx + 1,
                      "管理层" if role == "mgmt" else "队员", name))

    # ---- 重算每人时长/班数（含手动调整后的结果）----
    load = {p["name"]: 0 for p in all_people}
    shift_count = {p["name"]: 0 for p in all_people}
    for (d, s), a in assignments.items():
        for cell in a["mgmt"]:
            if cell == PREP_MARK:
                continue
            nm = cell[:-len(MGMT_MARK)] if cell.endswith(MGMT_MARK) else cell
            if nm:
                load[nm] = load.get(nm, 0) + SLOT_HOURS[s]
                shift_count[nm] = shift_count.get(nm, 0) + 1
        for cell in a["member"]:
            if cell == SUPPLEMENT_MARK or not cell:
                continue
            load[cell] = load.get(cell, 0) + SLOT_HOURS[s]
            shift_count[cell] = shift_count.get(cell, 0) + 1

    load_summary = sorted(
        ((p["name"], load.get(p["name"], 0), shift_count.get(p["name"], 0))
         for p in all_people),
        key=lambda x: (-x[1], -x[2], x[0]))
    return assignments, notes, load_summary


# ============================================================
# 写入值班表
# ============================================================


def backup_if_needed():
    if not BACKUP or not os.path.exists(OUTPUT_FILE):
        return None
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    base, ext = os.path.splitext(OUTPUT_FILE)
    backup = "%s_备份_%s%s" % (base, stamp, ext)
    try:
        openpyxl.load_workbook(OUTPUT_FILE).save(backup)
    except Exception:
        import shutil
        shutil.copy2(OUTPUT_FILE, backup)
    return backup


def write_schedule(assignments):
    backup = backup_if_needed()

    if os.path.exists(OUTPUT_FILE):
        wb = openpyxl.load_workbook(OUTPUT_FILE)
    else:
        wb = openpyxl.Workbook()
    ws = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.active
    ws.title = "Sheet1"

    # 清空旧内容
    for row in ws.iter_rows(min_row=1, max_row=80, max_col=9):
        for c in row:
            c.value = None

    # 表头
    ws.cell(row=1, column=1, value="时段\\时间")
    for i, d in enumerate(DATES):
        ws.cell(row=1, column=2 + i, value=d)

    # 逐时段写名字（一人一格竖排，管理层在前）
    r = 1
    n_slot = len(SLOTS)
    for s in range(n_slot):
        r += 1
        label_row = r
        # 队员格子上限 = 必需人数
        member_capacity = MEMBER_NEED[s]
        rows_needed = MGMT_NEED + member_capacity
        name_rows = list(range(r + 1, r + 1 + rows_needed))
        r = name_rows[-1]
        ws.cell(row=label_row, column=1, value=SLOTS[s])
        for d in range(len(DATES)):
            col = 2 + d
            mgmt = assignments[(d, s)]["mgmt"]
            member = assignments[(d, s)]["member"]
            for k in range(MGMT_NEED):
                ws.cell(row=name_rows[k], column=col,
                        value=mgmt[k] if k < len(mgmt) else "")
            for k in range(member_capacity):
                ws.cell(row=name_rows[MGMT_NEED + k], column=col,
                        value=member[k] if k < len(member) else "")

    # 说明行
    note_row = r + 2
    ws.cell(row=note_row, column=1,
            value="说明：带「%s」为管理层；「%s」表示队员不足、需手动安排。「%s」= 准备日（不排队员）。" %
                  (MGMT_MARK, SUPPLEMENT_MARK, PREP_MARK))

    # 简单格式：表头加粗、冻结首行首列
    from openpyxl.styles import Font
    bold = Font(bold=True)
    for c in ws[1]:
        c.font = bold
    for rr in range(2, r + 1):
        ws.cell(row=rr, column=1).font = bold
    ws.freeze_panes = "B2"
    ws.column_dimensions["A"].width = 16
    for col in "BCDEFGHI":
        ws.column_dimensions[col].width = 18

    wb.save(OUTPUT_FILE)
    return backup


# ============================================================
# 报告
# ============================================================


def build_report(assignments, notes, load_summary, warnings):
    lines = []
    lines.append("迎新排班结果报告")
    lines.append("生成时间：%s" % datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    lines.append("=" * 60)
    lines.append("")
    lines.append("一、各时段安排")
    lines.append("-" * 60)
    prep_idx = set(DATES.index(x) for x in PREP_DATES if x in DATES)
    for d in range(len(DATES)):
        lines.append("【%s】" % DATES[d])
        if d in prep_idx:
            lines.append("  （准备日：管理层准备，不安排队员）")
            continue
        for s in range(len(SLOTS)):
            a = assignments[(d, s)]
            lines.append("  %-12s 管理层：%s" % (SLOTS[s], "、".join(a["mgmt"])))
            lines.append("  %-12s 队员：%s" % ("", "、".join(a["member"])))
    lines.append("")
    lines.append("二、每人总值班时长")
    lines.append("-" * 60)
    for name, hours, cnt in load_summary:
        lines.append("  %s：%d 小时（%d 班）" % (name, hours, cnt))
    lines.append("")
    lines.append("三、需手动处理 / 警告")
    lines.append("-" * 60)
    if warnings:
        for w in warnings:
            lines.append("  [警告] " + w)
    if notes:
        for n in notes:
            lines.append("  [提示] " + n)
    if not warnings and not notes:
        lines.append("  无")
    lines.append("")
    return "\n".join(lines)


# ============================================================
# 主流程
# ============================================================


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

    print("== 迎新排班程序 ==")
    print("读取收集表文件夹：%s" % INPUT_DIR)
    mgmt, members, warnings = collect_people()
    print("管理层 %d 人，队员 %d 人" % (len(mgmt), len(members)))
    if not mgmt and not members:
        print("没有读到任何人员数据，请检查 INPUT_DIR 与子文件夹名。")
        return

    assignments, notes, load_summary = solve(mgmt, members)
    backup = write_schedule(assignments)
    report = build_report(assignments, notes, load_summary, warnings)

    with open(REPORT_FILE, "w", encoding="utf-8") as f:
        f.write(report)

    print("结果已写入：%s" % OUTPUT_FILE)
    if backup:
        print("原文件已备份到：%s" % backup)
    print("排班报告：%s" % REPORT_FILE)
    if notes:
        print("\n需手动处理 %d 处（详见报告）：" % len(notes))
        for n in notes:
            print("  - " + n)


if __name__ == "__main__":
    main()
