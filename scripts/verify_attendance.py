# -*- coding: utf-8 -*-
"""
考勤-打卡双向核验脚本（甲方审核版）

用法:
    python verify_attendance.py <考勤表.xls> <刷卡数据.xls> [--json 输出.json]

功能:
    1. 解析考勤表与打卡流水(xls/xlsx, 自动识别伪装后缀)
    2. 双向核验:
       - 高危1: 登记√但当天零打卡且无备注
       - 高危2: 登记√但当天零打卡、有备注 -> 输出流水事实供人工验证备注
       - 中危3: 重算实际服务天数/缺勤天数并与表内核对
       - 提示4: 有打卡未登记出勤(仅列出) / 迟到早退(提示)
    3. 输出 Markdown 格式的事实清单, 供模型按报告模板撰写最终审核报告

依赖: 仅 Python 标准库(xlsx 用 zipfile+xml 自解); 真正的二进制 .xls 用随包附带的 vendor/xlrd。
注意: 脚本只产出"事实", 备注措辞是否合规等判断由模型按 SKILL.md 规则完成。
"""
import argparse
import calendar
import json
import os
import re
import sys
import zipfile
from collections import defaultdict
from datetime import date, datetime, time, timedelta
from xml.etree import ElementTree as ET

# 技能自带 vendor/xlrd(真正的二进制 .xls 需要), 无需改环境变量
_VENDOR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "vendor")
if os.path.isdir(_VENDOR) and _VENDOR not in sys.path:
    sys.path.insert(0, _VENDOR)

# ---------- 状态词 ----------
PRESENT = {"√"}                       # 登记出勤
LEAVE_COUNT_AS_WORK = {"年", "调", "婚"}   # 计入出勤
LEAVE_ABSENT = {"事", "病", "培"}          # 计缺勤
REST = {"休"}
HALF_RE = re.compile(r"^0\.5\s*(.)")      # 0.5X 半天假
INACTIVE = {"已离职"}

_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_R_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_EXCEL_EPOCH = datetime(1899, 12, 30)
_BUILTIN_DATE_FMT = set(range(14, 23)) | set(range(45, 48))


def _force_utf8():
    """Windows 控制台默认 GBK, 直接打印 ✓/✗/⚠ 会 UnicodeEncodeError。"""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


_force_utf8()


def is_xlsx(path):
    """通过魔数判断真实格式(PK=zip/xlsx)。"""
    with open(path, "rb") as f:
        return f.read(2) == b"PK"


# ---------- xlsx 读取(标准库实现) ----------
def _col_index(ref):
    """'B12' -> 1; 取列号。"""
    n = 0
    for ch in ref:
        if ch.isalpha():
            n = n * 26 + (ord(ch.upper()) - 64)
        elif ch.isdigit():
            break
    return n - 1


def _date_style_ids(z, names):
    """返回 cellXfs 中属于日期/时间格式的样式索引集合。"""
    if "xl/styles.xml" not in names:
        return set()
    try:
        root = ET.fromstring(z.read("xl/styles.xml"))
    except ET.ParseError:
        return set()
    custom = set()
    for nf in root.iter(f"{_NS}numFmt"):
        code = (nf.get("formatCode") or "").lower()
        plain = re.sub(r'"[^"]*"|\[[^\]]*\]', "", code)
        if any(k in plain for k in ("yy", "dd", "h", "s", "am/pm", "上午", "下午")):
            custom.add(nf.get("numFmtId"))
    styles = set()
    xfs = root.find(f"{_NS}cellXfs")
    if xfs is None:
        return styles
    for idx, xf in enumerate(xfs.findall(f"{_NS}xf")):
        fid = xf.get("numFmtId") or "0"
        try:
            fid_num = int(fid)
        except ValueError:
            continue
        if fid_num in _BUILTIN_DATE_FMT or fid in custom:
            styles.add(idx)
    return styles


def _to_number(text):
    try:
        num = float(text)
    except (TypeError, ValueError):
        return text
    if num.is_integer() and abs(num) < 1e15:
        return int(num)
    return num


def _xlsx_grid(path):
    """读取首个工作表, 返回 (rows, sheet_name)。日期单元格还原为 datetime。"""
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        shared = []
        if "xl/sharedStrings.xml" in names:
            try:
                root = ET.fromstring(z.read("xl/sharedStrings.xml"))
                for si in root.iter(f"{_NS}si"):
                    shared.append("".join(t.text or "" for t in si.iter(f"{_NS}t")))
            except ET.ParseError:
                shared = []
        sheet_name, target = "", "xl/worksheets/sheet1.xml"
        if "xl/workbook.xml" in names:
            try:
                wb = ET.fromstring(z.read("xl/workbook.xml"))
                first = wb.find(f"{_NS}sheets/{_NS}sheet")
                if first is not None:
                    sheet_name = first.get("name") or ""
                    rid = first.get(f"{_R_NS}id")
                    if rid and "xl/_rels/workbook.xml.rels" in names:
                        for rel in ET.fromstring(z.read("xl/_rels/workbook.xml.rels")):
                            if rel.get("Id") == rid:
                                tgt = (rel.get("Target") or "").lstrip("/")
                                target = tgt if tgt.startswith("xl/") else "xl/" + tgt
                                break
            except ET.ParseError:
                pass
        if target not in names:
            candidates = sorted(n for n in names
                                if n.startswith("xl/worksheets/") and n.endswith(".xml"))
            if not candidates:
                raise SystemExit("xlsx 内未找到工作表, 文件可能已损坏, 请先人工打开确认")
            target = candidates[0]
        date_styles = _date_style_ids(z, names)
        data = z.read(target)

    rows = []
    try:
        sheet = ET.fromstring(data)
    except ET.ParseError:
        raise SystemExit("xlsx 工作表内容无法解析, 请先人工打开确认")
    for row in sheet.iter(f"{_NS}row"):
        cells = {}
        for cell in row.findall(f"{_NS}c"):
            idx = _col_index(cell.get("r") or "")
            if idx < 0:
                continue
            ctype = cell.get("t")
            v = cell.find(f"{_NS}v")
            raw = v.text if v is not None else None
            if ctype == "s":
                try:
                    val = shared[int(raw)] if raw else None
                except (ValueError, IndexError):
                    val = None
            elif ctype == "inlineStr":
                node = cell.find(f"{_NS}is")
                val = "".join(t.text or "" for t in node.iter(f"{_NS}t")) if node is not None else None
            elif ctype == "str":
                val = raw
            elif ctype == "b":
                val = raw == "1"
            elif ctype == "e":
                val = None
            elif raw is None or raw == "":
                val = None
            else:
                num = _to_number(raw)
                style = cell.get("s")
                is_date = False
                if style is not None:
                    try:
                        is_date = int(style) in date_styles
                    except ValueError:
                        is_date = False
                if is_date and isinstance(num, (int, float)):
                    val = _EXCEL_EPOCH + timedelta(days=float(num))
                else:
                    val = num
            if val is not None:
                cells[idx] = val
        r_attr = row.get("r")
        pos = int(r_attr) - 1 if r_attr and r_attr.isdigit() else len(rows)
        while len(rows) < pos:
            rows.append([])
        rows.append([cells.get(i) for i in range(max(cells) + 1)] if cells else [])
    return rows, sheet_name


def load_grid(path):
    """读取第一个工作表, 返回 (rows, sheet_name, engine)。

    自动兼容:
      - 伪装成 .xls 的 xlsx (PK 魔数) -> 标准库 zipfile + xml
      - 真正的二进制 .xls -> vendor/xlrd
    """
    if not os.path.isfile(path):
        raise SystemExit(f"文件不存在: {path}")
    try:
        size = os.path.getsize(path)
    except OSError as exc:
        raise SystemExit(f"无法读取文件 {path}: {exc}")
    if size == 0:
        raise SystemExit(f"文件是空的(0 字节): {path}\n处理办法: 重新导出该文件后重试。")
    if is_xlsx(path):
        try:
            rows, name = _xlsx_grid(path)
        except zipfile.BadZipFile:
            raise SystemExit(
                f"文件不是有效的 xlsx(压缩包结构损坏或不完整): {path}\n"
                "处理办法: 用 Excel/WPS 重新打开并另存后重试。")
        except PermissionError:
            raise SystemExit(f"文件被占用, 无法读取: {path}\n处理办法: 关闭正在打开该文件的程序后重试。")
        return rows, name, "xlsx(stdlib)"
    try:
        import xlrd
    except ImportError:
        raise SystemExit(
            "该文件是真正的二进制 .xls，当前环境缺少解析组件。\n"
            "处理办法: 用 Excel/WPS 另存为 .xlsx 后重试。")
    try:
        from xlrd import xldate
        wb = xlrd.open_workbook(path)
    except Exception as exc:
        raise SystemExit(f"无法打开该 .xls: {exc}\n处理办法: 用 Excel/WPS 另存为 .xlsx 后重试。")
    sh = wb.sheet_by_index(0)
    rows = []
    for r in range(sh.nrows):
        rec = []
        for c in range(sh.ncols):
            ctype = sh.cell_type(r, c)
            val = sh.cell_value(r, c)
            if ctype == 3:  # XL_CELL_DATE
                try:
                    val = xldate.xldate_as_datetime(val, wb.datemode)
                except Exception:
                    pass
            elif ctype == 0:  # XL_CELL_EMPTY
                val = None
            rec.append(val)
        rows.append(rec)
    return rows, sh.name, "xls(xlrd)"


def _cell(rows, r, c):
    """安全取单元格; 越界返回 None。"""
    if 0 <= r < len(rows) and 0 <= c < len(rows[r]):
        return rows[r][c]
    return None


def _s(v):
    """单元格转字符串; None/空 -> ''(避免 str(None) == 'None')。"""
    if v is None:
        return ""
    return str(v).strip()


# ---------- 打卡流水解析 ----------
def load_punches(path):
    """返回 ({姓名: {date: [time, ...]}}, 跳过的重复表头行数, engine)。"""
    rows, _, engine = load_grid(path)

    punches = defaultdict(lambda: defaultdict(list))
    header_count = 0
    col_idx = None  # (姓名列, 日期列, 时间列), 按表头名定位以兼容不同导出版本
    for row in rows:
        if not row or row[0] is None:
            continue
        first = _s(row[0])
        if first == "姓名":
            header_count += 1
            header = [_s(v) for v in row]
            try:
                col_idx = (header.index("姓名"),
                           next(i for i, v in enumerate(header) if "打卡日期" in v),
                           next(i for i, v in enumerate(header) if "打卡时间" in v))
            except StopIteration:
                raise SystemExit("流水表头中未找到'打卡日期/打卡时间'列, 表结构可能已变化, 请先人工确认")
            continue
        if col_idx is None:
            continue  # 表头前的杂行
        name = first
        if not name:
            continue
        d = _to_date(row[col_idx[1]] if col_idx[1] < len(row) else None)
        t = _to_time(row[col_idx[2]] if col_idx[2] < len(row) else None)
        if d and t:
            punches[name][d].append(t)
    for name in punches:
        for d in punches[name]:
            punches[name][d].sort()
    return punches, max(0, header_count - 1), engine


def _to_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and 20000 < float(v) < 80000:
        # Excel 序列日期(1900 基准)
        return date(1899, 12, 30) + timedelta(days=int(v))
    s = _s(v)
    if not s:
        return None
    s = s.split(" ")[0].split("T")[0]
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y年%m月%d日", "%Y%m%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def _to_time(v):
    if isinstance(v, datetime):
        return v.time()
    if isinstance(v, time):
        return v
    if isinstance(v, (int, float)) and 0 <= float(v) < 1:
        # Excel 时间小数
        minutes = int(round(float(v) * 24 * 60))
        return time(minutes // 60 % 24, minutes % 60)
    s = _s(v)
    if not s:
        return None
    for fmt in ("%H:%M:%S", "%H:%M", "%H时%M分", "%H时%M分%S秒"):
        try:
            return datetime.strptime(s, fmt).time()
        except ValueError:
            pass
    return None


# ---------- 考勤表解析 ----------
def load_attendance(path):
    """解析考勤表, 返回 (人员列表, 月份date, engine)。表结构变化时抛出说明性异常。"""
    rows, sheet_name, engine = load_grid(path)
    if not rows:
        raise SystemExit("考勤表为空, 请先人工确认")

    # 定位"姓名"所在表头行与日期列
    header_row = None
    name_col = None
    for r in range(min(10, len(rows))):
        for c in range(len(rows[r])):
            if _s(_cell(rows, r, c)) == "姓名":
                header_row, name_col = r, c
                break
        if header_row is not None:
            break
    if header_row is None:
        raise SystemExit("未找到'姓名'表头, 表结构可能已变化, 请先人工确认")

    # 部门/岗位列: 优先按表头名定位, 否则沿用约定列 1/2
    dept_col, post_col = 1, 2
    for c in range(len(rows[header_row])):
        v = _s(_cell(rows, header_row, c))
        if v == "部门":
            dept_col = c
        elif v == "岗位":
            post_col = c

    day_cols = {}  # day -> col
    for c in range(name_col + 1, len(rows[header_row])):
        v = _cell(rows, header_row, c)
        if isinstance(v, datetime):
            v = v.day
        elif isinstance(v, date):
            v = v.day
        elif isinstance(v, str):
            s = v.strip().rstrip("日")
            if s.isdigit():
                v = int(s)
        if isinstance(v, float) and v == int(v):
            v = int(v)
        if isinstance(v, int) and 1 <= v <= 31:
            day_cols[v] = c
    if len(day_cols) < 28:
        raise SystemExit(f"仅识别到 {len(day_cols)} 个日期列, 表结构可能已变化, 请先人工确认")

    # 定位尾部统计列(在表头区任意行搜索关键词; 兼容合并单元格/两行表头)
    tail = {}
    for r in range(header_row + 1):
        for c in range(len(rows[r])):
            v = _s(_cell(rows, r, c))
            if not v:
                continue
            if "实际服务天数" in v:
                tail["service"] = c
            elif "缺勤天数" in v:
                tail["absent"] = c
            elif v == "备注":
                tail["remark"] = c
            elif "自然" in v and "天数" in v:
                tail["natural"] = c

    people = []
    for r in range(header_row + 1, len(rows)):
        name = _s(_cell(rows, r, name_col))
        if not name or name.startswith("说明"):
            continue
        dept = _s(_cell(rows, r, dept_col))
        post = _s(_cell(rows, r, post_col))
        days = {}
        for d, c in day_cols.items():
            days[d] = _s(_cell(rows, r, c))
        rec = {
            "dept": dept, "post": post, "name": name, "days": days,
            "remark": _s(_cell(rows, r, tail["remark"])) if "remark" in tail else "",
            "sheet_service": _num(_cell(rows, r, tail["service"])) if "service" in tail else None,
            "sheet_absent": _num(_cell(rows, r, tail["absent"])) if "absent" in tail else None,
            "sheet_natural": _num(_cell(rows, r, tail["natural"])) if "natural" in tail else None,
        }
        people.append(rec)

    # 月份: 优先用表内标题(如 R1 "2026年10月考勤表"), 其次 sheet 名(易残留旧月份)
    title_month = None
    for r in range(min(10, len(rows))):
        for c in range(len(rows[r])):
            v = _s(_cell(rows, r, c))
            m = re.search(r"(20\d{2})\s*年\s*(\d{1,2})\s*月", v)
            if m:
                title_month = date(int(m.group(1)), int(m.group(2)), 1)
                break
        if title_month:
            break
    m = re.search(r"(20\d{2})[.\-/年](\d{1,2})", sheet_name)
    sheet_month = date(int(m.group(1)), int(m.group(2)), 1) if m else None
    month = title_month or sheet_month
    if title_month and sheet_month and title_month != sheet_month:
        print(f"⚠ 数据质量: 表内标题是 {title_month:%Y-%m}, 但 sheet 名 '{sheet_name}' 是 "
              f"{sheet_month:%Y-%m}; 已采用表内标题, 建议把 sheet 名改正确以免归档混淆",
              file=sys.stderr)
    return people, month, engine


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


# ---------- 班次模型 ----------
def shift_model(dept, post):
    """返回 (制度, 说明)。实际首末卡时间由流水聚类校准。"""
    if dept in ("综合管理部", "客户服务部"):
        return "8h", "做五休二, 8小时"
    if dept == "保洁部":
        return "8h", "单休, 8小时"
    if dept == "工程部":
        if "高配" in post:
            return "24h", "24小时, 做一休二(下班卡在次日08:00左右)"
        return "8h", "做五休二, 8小时"
    if dept == "秩序部":
        if "队长" in post:
            return "8h", "队长, 8小时(以流水聚类为准)"
        return "12h", "月休4天, 12小时(白班7:00-19:00/晚班19:00-次日7:00)"
    return "?", "未知部门, 以流水聚类为准"


def cluster_1d(times, gap_minutes=75, max_clusters=3, min_size=3):
    """对时间做1-N聚类(按大间隔切分), 返回样本数>=min_size的簇中心(分钟)。
    用于兼容一人多班次(如早班/中班/倒班), 避免把另一班次误判为迟到早退。"""
    if not times:
        return []
    mins = sorted(t.hour * 60 + t.minute for t in times)
    clusters = [mins]
    while len(clusters) < max_clusters:
        best = None
        for ci, cl in enumerate(clusters):
            for i in range(len(cl) - 1):
                gap = cl[i + 1] - cl[i]
                if gap > gap_minutes and (best is None or gap > best[0]):
                    best = (gap, ci, i)
        if best is None:
            break
        _, ci, i = best
        cl = clusters[ci]
        clusters[ci:ci + 1] = [cl[: i + 1], cl[i + 1:]]
    return [sum(c) // len(c) for c in clusters if len(c) >= min_size]


def nearest(center_list, t):
    m = t.hour * 60 + t.minute
    return min(center_list, key=lambda c: abs(c - m))


# ---------- 主核验 ----------
def main():
    ap = argparse.ArgumentParser(description="考勤-打卡双向核验")
    ap.add_argument("attendance", help="考勤表 .xls/.xlsx")
    ap.add_argument("punches", help="打卡流水 .xls/.xlsx")
    ap.add_argument("--json", dest="json_out", help="同时输出JSON")
    args = ap.parse_args()

    punches, dup_headers, punch_engine = load_punches(args.punches)
    people, month, sheet_engine = load_attendance(args.attendance)
    if month is None:
        all_dates = [d for p in punches.values() for d in p]
        month = date(all_dates[0].year, all_dates[0].month, 1) if all_dates else None
    if month is None:
        raise SystemExit("无法确定考勤月份: sheet 名不含年份月份且流水无日期, 请先人工确认")

    out = {"month": str(month), "skipped_dup_headers": dup_headers,
           "high1": [], "high2": [], "mid3": [], "info_unregistered": [],
           "late_early": [], "remark_check": [],
           "not_found_in_punches": [], "not_found_in_sheet": []}

    remark_day_re = re.compile(r"(\d{1,2})\s*[号日]")
    month_days = calendar.monthrange(month.year, month.month)[1]

    for p in people:
        name, dept, post = p["name"], p["dept"], p["post"]
        kind, model_note = shift_model(dept, post)
        pp = punches.get(name)
        if pp is None:
            out["not_found_in_punches"].append(f"{name}({dept}/{post})")
            pp = {}

        # 该人班次聚类(用√日首末卡)
        firsts, lasts = [], []
        for d, st in p["days"].items():
            if st in PRESENT and d <= month_days:
                dd = date(month.year, month.month, d)
                if dd in pp and pp[dd]:
                    firsts.append(pp[dd][0])
                    lasts.append(pp[dd][-1])
        first_centers = cluster_1d(firsts)
        last_centers = cluster_1d(lasts)

        # 备注提及的日期
        remark_days = set(int(x) for x in remark_day_re.findall(p["remark"]))

        calc_absent = 0.0
        in_service = 0.0
        for d, st in sorted(p["days"].items()):
            if d > month_days:
                continue  # 30 天月份即使表头有 31 列也不计入
            dd = date(month.year, month.month, d)
            if not st or st in INACTIVE:
                if dd in pp:
                    out["info_unregistered"].append(
                        f"{name}({dept}) {d}号 状态[{st or '空白'}]但有打卡 "
                        f"{fmt_times(pp[dd])} -> 需关注")
                continue
            half = HALF_RE.match(st)
            # 实际服务天数 = 在职天数(含休息日) − 事假 − 病假 − 培训
            in_service += 1
            if half:
                if half.group(1) in LEAVE_ABSENT:
                    calc_absent += 0.5
            elif st in LEAVE_ABSENT:
                calc_absent += 1

            if st in PRESENT:
                if dd not in pp or not pp[dd]:
                    entry = {
                        "name": name, "dept": dept, "post": post, "day": d,
                        "shift": model_note,
                        "prev_day": fmt_times(pp.get(dd - timedelta(days=1), [])),
                        "next_day": fmt_times(pp.get(dd + timedelta(days=1), [])),
                        "remark": p["remark"],
                    }
                    if d in remark_days:
                        out["high2"].append(entry)
                    else:
                        out["high1"].append(entry)
                else:
                    # 迟到早退提示(与本人聚类中心比较, 阈值30分钟)
                    if first_centers and len(firsts) >= 4:
                        c = nearest(first_centers, pp[dd][0])
                        if pp[dd][0].hour * 60 + pp[dd][0].minute - c > 30:
                            out["late_early"].append(
                                f"{name}({dept}) {d}号 首卡{pp[dd][0].strftime('%H:%M')}"
                                f"晚于常规{c // 60:02d}:{c % 60:02d}超30分钟 ⚠")
                    if last_centers and len(lasts) >= 4:
                        c = nearest(last_centers, pp[dd][-1])
                        if c - (pp[dd][-1].hour * 60 + pp[dd][-1].minute) > 30:
                            out["late_early"].append(
                                f"{name}({dept}) {d}号 末卡{pp[dd][-1].strftime('%H:%M')}"
                                f"早于常规{c // 60:02d}:{c % 60:02d}超30分钟 ⚠")
            elif st in REST or st in LEAVE_ABSENT or st in LEAVE_COUNT_AS_WORK:
                if dd in pp and pp[dd]:
                    out["info_unregistered"].append(
                        f"{name}({dept}) {d}号 登记[{st}]但有打卡 {fmt_times(pp[dd])}"
                        f"(多上班属正常, 供参考)")

        # 缺卡备注逐条验证: 解析备注中"N号早/晚缺卡"声明, 与流水比对
        if "缺卡" in p["remark"]:
            for day, side in parse_missing_claims(p["remark"]):
                if day > month_days:
                    continue
                dd = date(month.year, month.month, day)
                ts = pp.get(dd, [])
                verdict = check_missing_claim(ts, side, pp, dd)
                out["remark_check"].append(
                    f"{name}({dept}) 备注'{day}号{side}缺卡' -> 当天实际[{fmt_times(ts)}] {verdict}")

        # 中危3: 天数核对
        calc_service = in_service - calc_absent
        if p["sheet_service"] is not None and abs(calc_service - p["sheet_service"]) > 0.01:
            out["mid3"].append(
                f"{name}({dept}) 实际服务天数 表内{p['sheet_service']:g} vs 重算{calc_service:g}")
        if p["sheet_absent"] is not None and abs(calc_absent - p["sheet_absent"]) > 0.01:
            out["mid3"].append(
                f"{name}({dept}) 缺勤天数 表内{p['sheet_absent']:g} vs 重算{calc_absent:g}")

    # 流水中有但考勤表中没有的人
    sheet_names = {p["name"] for p in people}
    for name in punches:
        if name not in sheet_names:
            out["not_found_in_sheet"].append(name)

    print(f"读取引擎: 考勤表 {sheet_engine} / 流水 {punch_engine}", file=sys.stderr)
    print_report(out)
    if args.json_out:
        with open(args.json_out, "w", encoding="utf-8") as f:
            json.dump(out, f, ensure_ascii=False, indent=2, default=str)


def parse_missing_claims(remark):
    """从备注解析缺卡声明, 返回 [(day, side)]。side为'早'/'晚'。
    兼容: '8号早、20号晚缺卡' / '10、19号早缺卡' / '16号晚、22号早缺卡'。
    未标早晚的日期继承其后最近的早晚标注。"""
    claims = []
    for seg in re.findall(r"((?:\d{1,2}\s*号?\s*[早晚]?\s*[、，,]?\s*)+)缺卡", remark):
        tokens = re.findall(r"(\d{1,2})\s*号?\s*([早晚])?", seg)
        last_side = "?"
        filled = []
        for day, side in reversed(tokens):
            if side:
                last_side = side
            filled.append((int(day), side or last_side))
        claims.extend(reversed(filled))
    return claims


def check_missing_claim(ts, side, pp, dd):
    """初步判定缺卡声明与流水是否吻合。早侧=12:00前, 晚侧=12:00及之后。"""
    if not ts:
        nxt = pp.get(dd + timedelta(days=1), [])
        note = f", 次日卡{fmt_times(nxt)}" if nxt else ""
        return f"✓ 当天零打卡(倒班/24h岗注意跨天卡{note}), 与声明不冲突, 需人工确认措辞"
    has_am = any(t.hour < 12 for t in ts)
    has_pm = any(t.hour >= 12 for t in ts)
    if side == "早" and has_am:
        return "✗ 存疑: 声称早缺卡但当天有上午卡"
    if side == "晚" and has_pm:
        return "✗ 存疑: 声称晚缺卡但当天有下午/晚间卡"
    return "✓ 吻合"


def fmt_times(ts):
    return "/".join(t.strftime("%H:%M") for t in ts) if ts else "无"


def print_report(out):
    print(f"# 核验事实清单 ({out['month']})")
    print(f"重复表头行已跳过: {out['skipped_dup_headers']} 行\n")

    print(f"## ★高危1 登记√但零打卡且无备注 ({len(out['high1'])}条) -> 必须清零后才能提交")
    for e in out["high1"]:
        print(f"- {e['name']}({e['dept']}/{e['post']}, {e['shift']}) {e['day']}号零打卡; "
              f"前一日卡:{e['prev_day']}; 后一日卡:{e['next_day']}; 备注:{e['remark'] or '无'}")

    print(f"\n## ★高危2 登记√但零打卡、有备注 ({len(out['high2'])}条) -> 逐条验证备注")
    for e in out["high2"]:
        print(f"- {e['name']}({e['dept']}/{e['post']}, {e['shift']}) {e['day']}号零打卡; "
              f"前一日卡:{e['prev_day']}; 后一日卡:{e['next_day']}; 备注:{e['remark']}")

    print(f"\n## ☆中危3 天数重算不符 ({len(out['mid3'])}条)")
    for s in out["mid3"]:
        print(f"- {s}")

    print(f"\n## 缺卡备注逐条验证 ({len(out['remark_check'])}条)")
    for s in out["remark_check"]:
        print(f"- {s}")

    print(f"\n## ☆提示 有打卡未登记出勤/需关注 ({len(out['info_unregistered'])}条)")
    for s in out["info_unregistered"]:
        print(f"- {s}")

    print(f"\n## ☆提示 迟到早退 ({len(out['late_early'])}条)")
    for s in out["late_early"]:
        print(f"- {s}")

    if out["not_found_in_punches"]:
        print(f"\n## 考勤表有但流水无此人 ({len(out['not_found_in_punches'])}人)")
        for s in out["not_found_in_punches"]:
            print(f"- {s}")
    if out["not_found_in_sheet"]:
        print(f"\n## 流水有但考勤表无此人 ({len(out['not_found_in_sheet'])}人)")
        for s in out["not_found_in_sheet"]:
            print(f"- {s}")


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as exc:  # 兜底: 不让用户看到裸堆栈
        print(f"核验中断: {type(exc).__name__}: {exc}", file=sys.stderr)
        print("文件可能不完整、格式特殊或被占用。请用 Excel/WPS 打开确认后另存为 .xlsx 重试。",
              file=sys.stderr)
        sys.exit(1)
