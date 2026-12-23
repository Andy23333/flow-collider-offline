# -*- coding: utf-8 -*-
"""
流水碰撞脱敏工具 - 核心引擎
================================
纯 Python 标准库实现，不依赖 openpyxl / pandas / 任何第三方库，也不联网。

功能：
  1. 读取多份银行/支付流水 xlsx，自动识别两套模板（银行卡 37 列 / 支付平台 36 列）
  2. 身份归一化：把姓名、卡号、账号、手机号、证件号统一成"身份节点"，
     用并查集把同一自然人的多个标识合并，跨文件一致地映射为假名 ID
  3. 资金碰撞：以每个文件为一个账户主体，用每笔交易的对手身份去匹配
     其他文件的本人身份，找出主体之间的资金往来；并聚合脱敏后的资金网络
  4. 输出：脱敏流水、资金往来关系、主体碰撞结果、身份映射表（本地留存）

作者：WorkBuddy  版本：1.0
"""

import os
import re
import io
import zipfile
import hashlib
import datetime
import xml.etree.ElementTree as ET

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
Q = lambda tag: "{%s}%s" % (NS, tag)

# ---------------------------------------------------------------------------
# 一、xlsx 读写（纯标准库）
# ---------------------------------------------------------------------------

def col_to_idx(ref):
    """'AA' -> 27"""
    n = 0
    for ch in ref:
        if ch.isalpha():
            n = n * 26 + (ord(ch.upper()) - 64)
        else:
            break
    return n - 1


def idx_to_col(i):
    """0 -> A, 26 -> AA"""
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def read_xlsx(path):
    """读取第一个工作表，返回 (headers:list[str], rows:list[list[str]])。"""
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        shared = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall(Q("si")):
                shared.append("".join(t.text or "" for t in si.iter(Q("t"))))

        # 找到第一个 worksheet
        sheet = None
        for n in names:
            if re.match(r"xl/worksheets/sheet\d+\.xml$", n):
                sheet = n
                break
        if sheet is None:
            raise ValueError("未找到工作表 XML：%s" % path)

        root = ET.fromstring(z.read(sheet))
        grid = {}
        max_col = -1
        for row in root.findall(".//%s/%s" % (Q("sheetData"), Q("row"))):
            ridx = int(row.get("r", "0")) - 1
            for c in row.findall(Q("c")):
                ref = c.get("r", "")
                cidx = col_to_idx(ref)
                if cidx > max_col:
                    max_col = cidx
                t = c.get("t")
                v = c.find(Q("v"))
                isel = c.find(Q("is"))
                val = ""
                if t == "s" and v is not None:
                    try:
                        val = shared[int(v.text)]
                    except (ValueError, IndexError):
                        val = ""
                elif t == "inlineStr" and isel is not None:
                    val = "".join(x.text or "" for x in isel.iter(Q("t")))
                elif v is not None:
                    val = v.text or ""
                grid[(ridx, cidx)] = val

        if not grid:
            return [], []
        max_row = max(k[0] for k in grid)
        headers = [grid.get((0, c), "") for c in range(max_col + 1)]
        rows = []
        for r in range(1, max_row + 1):
            rows.append([grid.get((r, c), "") for c in range(max_col + 1)])
        return headers, rows


def _xml_escape(s):
    return (s.replace("&", "&amp;").replace("<", "&lt;")
             .replace(">", "&gt;").replace('"', "&quot;"))


def write_xlsx(path, sheets):
    """写出 xlsx。sheets = [(sheet_name, headers:list, rows:list[list]), ...]"""
    content_types = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>']
    wb_sheets = []
    wb_rels = []
    for i, (name, _, _) in enumerate(sheets, 1):
        content_types.append('<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % i)
        wb_sheets.append('<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (_xml_escape(name[:31]), i, i))
        wb_rels.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet%d.xml"/>' % (i, i))
    content_types.append('</Types>')

    workbook = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="%s" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets>%s</sheets></workbook>' % (NS, "".join(wb_sheets)))
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>')
    wb_rels_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>' % "".join(wb_rels))

    styles = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="%s">'
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>'
        '<fills count="3"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF2F5496"/><bgColor indexed="64"/></patternFill></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        '</styleSheet>' % NS)

    sheet_xmls = []
    for name, headers, rows in sheets:
        buf = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
               '<worksheet xmlns="%s">' % NS]
        # 列宽
        ncols = max(len(headers), max((len(r) for r in rows), default=0))
        buf.append('<cols>')
        for c in range(ncols):
            width = 16
            for r in [headers] + rows[:200]:
                if c < len(r):
                    ln = sum(2 if ord(ch) > 127 else 1 for ch in str(r[c]))
                    width = max(width, min(ln + 2, 42))
            buf.append('<col min="%d" max="%d" width="%d" customWidth="1"/>' % (c + 1, c + 1, width))
        buf.append('</cols>')
        buf.append('<sheetData>')
        # 表头（样式 1）
        buf.append('<row r="1">')
        for c, h in enumerate(headers):
            buf.append('<c r="%s1" t="inlineStr" s="1"><is><t>%s</t></is></c>' % (idx_to_col(c), _xml_escape(str(h))))
        buf.append('</row>')
        # 数据
        for ri, row in enumerate(rows, 2):
            buf.append('<row r="%d">' % ri)
            for ci in range(len(headers)):
                v = row[ci] if ci < len(row) else ""
                buf.append('<c r="%s%d" t="inlineStr"><is><t>%s</t></is></c>' % (idx_to_col(ci), ri, _xml_escape(str(v))))
            buf.append('</row>')
        buf.append('</sheetData></worksheet>')
        sheet_xmls.append("".join(buf))

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "".join(content_types))
        z.writestr("_rels/.rels", rels)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", wb_rels_xml)
        z.writestr("xl/styles.xml", styles)
        for i, x in enumerate(sheet_xmls, 1):
            z.writestr("xl/worksheets/sheet%d.xml" % i, x)


# ---------------------------------------------------------------------------
# 二、字段映射（两套模板 → 统一规范字段）
# ---------------------------------------------------------------------------

BANK_MAP = {
    "self_acct": ["查询账号"],
    "self_name": ["查询账号姓名"],
    "other_name": ["对方账号姓名"],
    "other_acct": ["对方账号卡号", "对方账号"],
    "other_idno": ["对方证件号码"],
    "amount": ["金额"],
    "balance": ["余额"],
    "direction": ["借贷标志"],
    "time": ["交易时间"],
    "memo": ["交易摘要", "备注"],
    "txid": ["交易流水号", "凭证号"],
    "merchant": ["商户名称"],
    "bank_name": ["账号开户行"],
    "other_bank": ["对方账号开户行"],
}

PAY_MAP = {
    "self_acct": ["付款方的支付帐号", "支付帐号"],
    "self_name": [],
    "other_name": ["商户名称", "收款方名称"],
    "other_acct": ["收款方的支付帐号", "收款方银行卡所属银行卡号"],
    "other_idno": [],
    "amount": ["交易金额"],
    "balance": ["交易余额"],
    "direction": ["交易主体的出入账标识"],
    "time": ["交易时间"],
    "memo": ["备注"],
    "txid": ["交易流水号", "支付订单号"],
    "merchant": ["商户名称"],
    "bank_name": ["付款方银行卡所属银行名称"],
    "other_bank": ["收款方银行卡所属银行名称"],
}

PLACEHOLDERS = {"", "-", "--", "隐藏", "无", "null", "none", "n/a", "null", "/", "——"}


def is_placeholder(v):
    return str(v).strip().lower() in PLACEHOLDERS


def norm_text(v):
    """归一化文本：去占位符、去空白、去全角空格。"""
    if v is None:
        return ""
    s = str(v).strip()
    if is_placeholder(s):
        return ""
    s = s.replace(" ", "").replace("\u3000", "").replace("\t", "")
    return s


def clean_name(v):
    """清洗姓名：去 '(商户)' 等后缀。"""
    s = norm_text(v)
    if not s:
        return ""
    s = re.sub(r"[（(](?:商户|个人|个体|公司)[）)]", "", s).strip()
    return s


def parse_amount(v):
    """从可能含噪声的字符串中提取数值。"""
    s = norm_text(v)
    if not s:
        return 0.0
    m = re.search(r"-?\d[\d,]*\.?\d*", s)
    if not m:
        return 0.0
    try:
        return float(m.group().replace(",", ""))
    except ValueError:
        return 0.0


def detect_template(headers):
    """根据列头判断模板类型。"""
    hs = set(headers)
    if "查询账号" in hs or "对方账号姓名" in hs:
        return "BANK", BANK_MAP
    if "支付订单号" in hs or "交易主体的出入账标识" in hs:
        return "PAY", PAY_MAP
    # 兜底：按关键词
    if "金额" in hs and "借贷标志" in hs:
        return "BANK", BANK_MAP
    if "交易金额" in hs:
        return "PAY", PAY_MAP
    return "UNKNOWN", {}


def get_field(row_dict, names):
    for n in names:
        if n in row_dict and norm_text(row_dict[n]):
            return row_dict[n]
    return ""


# ---------------------------------------------------------------------------
# 三、身份图（并查集）与假名映射
# ---------------------------------------------------------------------------

class IdentityGraph:
    """身份节点图：节点 = (类型, 归一化值)，用并查集合并同一自然人。"""

    def __init__(self):
        self.parent = {}
        self.meta = {}          # node_id -> {"kind":.., "value":..}
        self._id = 0

    def _new_id(self):
        self._id += 1
        return self._id

    def node(self, kind, value):
        value = norm_text(value)
        if not value:
            return None
        key = (kind, value)
        for nid, m in self.meta.items():
            if m["kind"] == kind and m["value"] == value:
                return nid
        nid = self._new_id()
        self.parent[nid] = nid
        self.meta[nid] = {"kind": kind, "value": value}
        return nid

    def find(self, x):
        if x is None:
            return None
        while self.parent[x] != x:
            self.parent[x] = self.parent[self.parent[x]]
            x = self.parent[x]
        return x

    def union(self, a, b):
        a, b = self.find(a), self.find(b)
        if a is None or b is None or a == b:
            return
        # 小树挂大树
        if a < b:
            self.parent[b] = a
        else:
            self.parent[a] = b

    def union_all(self, nodes):
        nodes = [n for n in nodes if n is not None]
        for n in nodes[1:]:
            self.union(nodes[0], n)
        return self.find(nodes[0]) if nodes else None


# ---------------------------------------------------------------------------
# 四、碰撞引擎
# ---------------------------------------------------------------------------

class FlowCollider:
    def __init__(self, log=None):
        self.log = log or (lambda msg: None)
        self.graph = IdentityGraph()
        self.files = []          # {"path","label","template","headers","rows"}
        self.records = []        # 规范化后的流水
        self.pseudonyms = {}     # root_id -> "P0001"
        self.subjects = {}       # label -> root_id（该文件本人实体）
        self.root_labels = {}    # root_id -> [label,...]

    # ---- 载入 ----
    def add_file(self, path, label=None):
        headers, rows = read_xlsx(path)
        tpl, fmap = detect_template(headers)
        if label is None:
            label = os.path.splitext(os.path.basename(path))[0]
        self.log("载入 [%s] 模板=%s 列数=%d 数据行=%d" % (label, tpl, len(headers), len(rows)))
        self.files.append({"path": path, "label": label, "template": tpl,
                           "map": fmap, "headers": headers, "rows": rows})
        return tpl

    # ---- 构建身份图 ----
    def build(self):
        self.log("开始构建身份图与假名映射…")
        for f in self.files:
            fmap = f["map"]
            if not fmap:
                self.log("  ! [%s] 未识别模板，跳过" % f["label"])
                continue
            selfgrid = self.graph
            for ri, raw in enumerate(f["rows"], 2):
                rowdict = {}
                for ci, h in enumerate(f["headers"]):
                    if h:
                        rowdict[h] = raw[ci] if ci < len(raw) else ""

                self_name = clean_name(get_field(rowdict, fmap.get("self_name", [])))
                self_acct = norm_text(get_field(rowdict, fmap.get("self_acct", [])))
                other_name = clean_name(get_field(rowdict, fmap.get("other_name", [])))
                other_acct = norm_text(get_field(rowdict, fmap.get("other_acct", [])))
                other_idno = norm_text(get_field(rowdict, fmap.get("other_idno", [])))
                amount = parse_amount(get_field(rowdict, fmap.get("amount", [])))
                direction_raw = norm_text(get_field(rowdict, fmap.get("direction", [])))
                direction = self._norm_direction(direction_raw)
                tm = norm_text(get_field(rowdict, fmap.get("time", [])))
                memo = norm_text(get_field(rowdict, fmap.get("memo", [])))
                txid = norm_text(get_field(rowdict, fmap.get("txid", [])))

                # 身份节点
                self_nodes = []
                if self_name:
                    self_nodes.append(selfgrid.node("NAME", self_name))
                if self_acct:
                    self_nodes.append(selfgrid.node("ACCT", self_acct))
                other_nodes = []
                if other_name:
                    other_nodes.append(selfgrid.node("NAME", other_name))
                if other_acct:
                    # 判断是手机号还是账号
                    kind = "PHONE" if re.fullmatch(r"1\d{10}", other_acct) else "ACCT"
                    other_nodes.append(selfgrid.node(kind, other_acct))
                if other_idno:
                    other_nodes.append(selfgrid.node("IDNO", other_idno))

                self_root = selfgrid.union_all(self_nodes)
                other_root = selfgrid.union_all(other_nodes)

                rec = {
                    "file": f["label"], "row": ri, "time": tm,
                    "amount": amount, "direction": direction,
                    "self_root": self_root, "other_root": other_root,
                    "self_name": self_name, "self_acct": self_acct,
                    "other_name": other_name, "other_acct": other_acct,
                    "memo": memo, "txid": txid,
                }
                self.records.append(rec)

            # 该文件主体 = 出现最多的 self_root
            roots = [r["self_root"] for r in self.records
                     if r["file"] == f["label"] and r["self_root"] is not None]
            if roots:
                best = max(set(roots), key=roots.count)
                self.subjects[f["label"]] = best
                self.log("  主体 [%s] 身份节点=%d" % (f["label"], best))

        self._assign_pseudonyms()
        self.log("身份图构建完成：%d 个身份节点，%d 个独立自然人" %
                 (len(self.graph.meta), len(self.pseudonyms)))

    def _norm_direction(self, v):
        s = str(v)
        if s in ("贷", "入账", "收入", "入", "贷记", "IN"):
            return "IN"
        if s in ("借", "出账", "支出", "出", "借记", "OUT"):
            return "OUT"
        return "UNKNOWN"

    def _assign_pseudonyms(self):
        """为每个连通分量分配假名；主体用 S 前缀，其余用 P 前缀。"""
        roots = {}
        for nid in self.graph.meta:
            r = self.graph.find(nid)
            roots.setdefault(r, []).append(nid)

        subject_roots = {}
        for label, root in self.subjects.items():
            sr = self.graph.find(root)
            subject_roots[sr] = label

        # 主体优先编号
        idx_p, idx_s = 0, 0
        ordered = sorted(roots.keys())
        for r in subject_roots:
            if r not in self.pseudonyms:
                idx_s += 1
                self.pseudonyms[r] = "S%04d" % idx_s
        for r in ordered:
            if r not in self.pseudonyms:
                idx_p += 1
                self.pseudonyms[r] = "P%04d" % idx_p

        for root, labels in subject_roots.items():
            self.root_labels.setdefault(self.graph.find(root), []).append(labels)

    def _pid(self, root):
        if root is None:
            return ""
        return self.pseudonyms.get(self.graph.find(root), "?")

    # ---- 碰撞 ----
    def collide(self):
        self.log("开始资金碰撞分析…")
        subject_of_root = {}
        for label, root in self.subjects.items():
            subject_of_root[self.graph.find(root)] = label

        # 主体间往来（以聚合边形式）
        edges = {}   # (from_label, to_label) -> {"count","amount","times":[]}
        # 全量假名网络
        net = {}     # (from_pid, to_pid) -> {"count","amount","files":set,"times":[]}

        for r in self.records:
            other_root = r["other_root"]
            self_root = r["self_root"]
            if other_root is None:
                continue
            other_root = self.graph.find(other_root)
            self_pid = self._pid(self_root)
            other_pid = self._pid(other_root)
            if not self_pid or not other_pid or self_pid == other_pid:
                continue

            # 资金方向：OUT 表示本人付给对手；IN 表示对手付给本人
            if r["direction"] == "OUT":
                from_pid, to_pid = self_pid, other_pid
            elif r["direction"] == "IN":
                from_pid, to_pid = other_pid, self_pid
            else:
                from_pid, to_pid = self_pid, other_pid

            k = (from_pid, to_pid)
            e = net.setdefault(k, {"count": 0, "amount": 0.0, "files": set(), "times": []})
            e["count"] += 1
            e["amount"] += r["amount"]
            e["files"].add(r["file"])
            if r["time"]:
                e["times"].append(r["time"])

            # 对手是否为其它文件的主体
            if other_root in subject_of_root:
                target_label = subject_of_root[other_root]
                if target_label != r["file"]:
                    if r["direction"] == "OUT":
                        a, b = r["file"], target_label
                    else:
                        a, b = target_label, r["file"]
                    ek = (a, b)
                    ed = edges.setdefault(ek, {"count": 0, "amount": 0.0, "times": []})
                    ed["count"] += 1
                    ed["amount"] += r["amount"]
                    if r["time"]:
                        ed["times"].append(r["time"])

        self.edges = edges
        self.net = net
        self.log("碰撞完成：主体间往来 %d 条，脱敏资金网络 %d 条" % (len(edges), len(net)))
        return edges, net

    # ---- 导出 ----
    def export(self, outdir):
        os.makedirs(outdir, exist_ok=True)
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

        # 1) 脱敏流水（合并）
        clean_rows = []
        for r in self.records:
            clean_rows.append([
                r["file"], r["row"], self._pid(r["self_root"]),
                self._pid(r["other_root"]), r["direction"],
                "%.2f" % r["amount"], r["time"], r["memo"],
                hashlib.md5(r["txid"].encode("utf-8")).hexdigest()[:16] if r["txid"] else "",
            ])
        p_clean = os.path.join(outdir, "01_脱敏流水_%s.xlsx" % ts)
        clean_headers = [
            "来源文件", "原行号", "本人假名ID", "对手假名ID", "收支方向",
            "金额", "交易时间", "摘要", "流水号哈希"]
        write_xlsx(p_clean, [("脱敏流水", clean_headers, clean_rows)])

        # 1b) 给 AI 看的版本：在 01 脱敏流水基础上删掉第一列“来源文件”
        #     其余列与顺序完全一致，便于直接交给 AI 做碰撞。
        ai_headers = clean_headers[1:]
        ai_rows = [row[1:] for row in clean_rows]
        p_ai = os.path.join(outdir, "01_给ai看的流水_%s.xlsx" % ts)
        write_xlsx(p_ai, [("脱敏流水", ai_headers, ai_rows)])

        # 2) 身份映射表（本地留存，敏感）
        groups = {}
        for nid, m in self.graph.meta.items():
            r = self.graph.find(nid)
            groups.setdefault(r, []).append(m)
        map_rows = []
        for r in sorted(groups.keys()):
            pid = self._pid(r)
            items = sorted(groups[r], key=lambda x: (x["kind"], x["value"]))
            kinds = "/".join(sorted(set(x["kind"] for x in items)))
            values = " | ".join(x["value"] for x in items)
            kind_label = {"NAME": "姓名", "ACCT": "账号", "PHONE": "手机号", "IDNO": "证件号"}
            kinds_cn = "/".join(kind_label.get(k, k) for k in sorted(set(x["kind"] for x in items)))
            map_rows.append([pid, "是" if r in self.pseudonyms and pid.startswith("S") else "否",
                             kinds_cn, values])
        p_map = os.path.join(outdir, "02_身份映射表_本地留存_勿外传_%s.xlsx" % ts)
        write_xlsx(p_map, [("身份映射", ["假名ID", "是否主体", "标识类型", "原始标识值（敏感）"], map_rows)])

        # 3) 主体间资金往来
        edge_rows = []
        for (a, b), e in sorted(self.edges.items(), key=lambda kv: -kv[1]["amount"]):
            ts_ = sorted(e["times"])
            edge_rows.append([a, b, e["count"], "%.2f" % e["amount"],
                              ts_[0] if ts_ else "", ts_[-1] if ts_ else ""])
        if not edge_rows:
            edge_rows.append(["（未发现主体间直接往来）", "", 0, "0.00", "", ""])
        p_edge = os.path.join(outdir, "03_主体间资金往来_%s.xlsx" % ts)
        write_xlsx(p_edge, [("主体往来", ["付款主体", "收款主体", "笔数", "金额合计", "最早时间", "最晚时间"], edge_rows)])

        # 4) 脱敏资金网络
        net_rows = []
        for (a, b), e in sorted(self.net.items(), key=lambda kv: -kv[1]["amount"]):
            ts_ = sorted(e["times"])
            net_rows.append([a, b, e["count"], "%.2f" % e["amount"],
                             ",".join(sorted(e["files"])),
                             ts_[0] if ts_ else "", ts_[-1] if ts_ else ""])
        if not net_rows:
            net_rows.append(["（无有效交易）", "", 0, "0.00", "", "", ""])
        p_net = os.path.join(outdir, "04_脱敏资金网络_%s.xlsx" % ts)
        write_xlsx(p_net, [("资金网络", ["付款方假名", "收款方假名", "笔数", "金额合计", "涉及文件", "最早时间", "最晚时间"], net_rows)])

        # 5) 处理摘要（文本）
        summary = []
        summary.append("流水碰撞脱敏工具 - 处理报告")
        summary.append("生成时间：%s" % datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        summary.append("")
        summary.append("一、输入文件")
        for f in self.files:
            summary.append("  - %s（模板 %s，数据行 %d）" % (f["label"], f["template"], len(f["rows"])))
        summary.append("")
        summary.append("二、统计")
        summary.append("  流水总行数：%d" % len(self.records))
        summary.append("  身份节点数：%d" % len(self.graph.meta))
        summary.append("  独立自然人数：%d" % len(self.pseudonyms))
        summary.append("  主体间资金往来：%d 条" % len(self.edges))
        summary.append("  脱敏资金网络：%d 条" % len(self.net))
        summary.append("")
        summary.append("三、输出文件")
        summary.append("  01 脱敏流水 —— 含“来源文件”列，可交给 AI 做碰撞，不含真实身份")
        summary.append("  01 给ai看的流水 —— 在 01 脱敏流水基础上去掉“来源文件”列，其余完全相同，供 AI 使用")
        summary.append("  02 身份映射表 —— 含真实身份，务必本地留存，切勿外传")
        summary.append("  03 主体间资金往来 —— 本工具碰撞结果")
        summary.append("  04 脱敏资金网络 —— 假名之间的资金关系")
        summary.append("")
        summary.append("四、说明")
        summary.append("  假名 ID：S 开头为账户主体，P 开头为其他自然人。")
        summary.append("  收支方向：OUT=本人付出，IN=本人收入（银行借贷已转换）。")
        summary.append("  占位符（隐藏/-/空）不计入身份，故样例模板碰撞结果可能为空属正常。")
        p_sum = os.path.join(outdir, "00_处理报告_%s.txt" % ts)
        with open(p_sum, "w", encoding="utf-8") as fh:
            fh.write("\n".join(summary))

        self.log("结果已导出到：%s" % outdir)
        return p_sum


# ---------------------------------------------------------------------------
# 五、流水合并（表头相同的多个分文件 → 按时间排序 + 重编序号）
# ---------------------------------------------------------------------------

# 自动识别时间列的候选列名（按优先级）
TIME_COL_CANDIDATES = [
    "交易时间", "交易日期", "交易时间(北京时间)", "交易发生时点", "日期", "时间",
    "交易时点", "记账日期", "记账时间", "清算日期", "交易datetime",
    "trade_time", "trade_date", "datetime", "time", "date",
]
# 自动识别序号列的候选列名（按优先级）
SEQ_COL_CANDIDATES = [
    "序号", "编号", "序", "no", "no.", "num", "number", "id",
    "原行号", "行号", "流水序号", "记录序号",
]


def _norm_header(s):
    """表头归一化：去空白、全角空格、BOM。"""
    return str(s or "").replace("\ufeff", "").replace("\u3000", "").strip()


def detect_time_col(headers):
    """在表头中自动识别时间列，返回列名；识别不到返回 None。"""
    norm = [_norm_header(h) for h in headers]
    lower = [h.lower() for h in norm]
    for cand in TIME_COL_CANDIDATES:
        cl = cand.lower()
        for i, h in enumerate(lower):
            if h == cl:
                return headers[i]
    # 退一步：列名里同时含"时"或"日"且含"间/期/点"等
    for i, h in enumerate(norm):
        if ("时间" in h or "日期" in h or "时点" in h) and "账单" not in h:
            return headers[i]
    return None


def detect_seq_col(headers):
    """在表头中自动识别序号列，返回列名；识别不到返回 None。"""
    norm = [_norm_header(h) for h in headers]
    lower = [h.lower() for h in norm]
    for cand in SEQ_COL_CANDIDATES:
        cl = cand.lower()
        for i, h in enumerate(lower):
            if h == cl:
                return headers[i]
    return None


def parse_time_key(v):
    """把时间值解析成可排序的 datetime；失败返回 None。"""
    s = str(v if v is not None else "").strip()
    if not s:
        return None
    fmts = [
        "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
        "%Y/%m/%d %H:%M:%S", "%Y/%m/%d %H:%M", "%Y/%m/%d",
        "%Y.%m.%d %H:%M:%S", "%Y.%m.%d %H:%M", "%Y.%m.%d",
        "%Y年%m月%d日 %H:%M:%S", "%Y年%m月%d日 %H:%M", "%Y年%m月%d日",
        "%Y%m%d%H%M%S", "%Y%m%d", "%Y-%m-%dT%H:%M:%S",
    ]
    for f in fmts:
        try:
            return datetime.datetime.strptime(s, f)
        except (ValueError, TypeError):
            continue
    # Excel 日期序列号（1900 日期系统）
    try:
        n = float(s)
        if 1 < n < 100000:
            return datetime.datetime(1899, 12, 30) + datetime.timedelta(days=n)
    except (ValueError, TypeError):
        pass
    return None


def merge_files(paths, outpath, time_col=None, seq_col=None,
                ascending=True, log=None):
    """
    合并多个表头相同的分文件，按时间排序并重编序号，结果写成一个 xlsx。

    paths     : 待合并文件绝对路径列表（≥1）
    outpath   : 输出 xlsx 路径
    time_col  : 排序依据的列名；None=自动识别
    seq_col   : 需要重编的序号列名；None=自动识别；识别不到则取第一列
    ascending : True=时间升序（从早到晚），False=降序
    log       : 可选日志回调 log(str)

    返回 dict：files / rows / time_col / seq_col / unparsed / out
    """
    def _log(m):
        if log:
            log(str(m))

    paths = [p for p in (paths or []) if p]
    if not paths:
        raise ValueError("没有待合并的文件。")
    if len(paths) < 2:
        _log("提示：仅 1 个文件，仍会执行排序与重编序号。")

    # 1) 逐文件读取并校验表头
    base_headers = None
    base_norm = None
    all_rows = []
    per_file = []
    for p in paths:
        headers, rows = read_xlsx(p)
        if not headers:
            raise ValueError("文件没有表头（可能为空或格式不受支持）：%s" % p)
        norm = [_norm_header(h) for h in headers]
        if base_norm is None:
            base_headers, base_norm = headers, norm
        elif norm != base_norm:
            diff = []
            for i in range(max(len(base_norm), len(norm))):
                a = base_norm[i] if i < len(base_norm) else "<无此列>"
                b = norm[i] if i < len(norm) else "<无此列>"
                if a != b:
                    diff.append("第%d列：首个文件=%r，本文件=%r" % (i + 1, a, b))
            first_name = os.path.basename(paths[0]) if paths else "首个文件"
            raise ValueError(
                "表头不一致，无法合并。\n  基准文件（第1个）：%s\n  冲突文件：%s\n"
                "差异如下（共 %d 处）：\n%s\n"
                "提示：合并要求所有分文件表头完全相同；若混入了本程序生成的“合并流水结果.xlsx”等结果文件，"
                "新版本已自动排除，请升级程序或手动剔除。"
                % (first_name, os.path.basename(p), len(diff), "\n".join(diff[:10]))
            )
        # 丢弃全空行；不足列补齐、超出列截断
        kept = 0
        for r in rows:
            if not any(str(x or "").strip() for x in r):
                continue
            rr = list(r[:len(base_headers)])
            while len(rr) < len(base_headers):
                rr.append("")
            all_rows.append(rr)
            kept += 1
        per_file.append((os.path.basename(p), kept))
        _log("  读取 %s：%d 条" % (os.path.basename(p), kept))

    ncol = len(base_headers)

    # 2) 确定时间列 / 序号列
    if time_col is None:
        time_col = detect_time_col(base_headers)
    if time_col is not None:
        tnorm = _norm_header(time_col)
        try:
            tidx = next(i for i, h in enumerate(base_headers) if _norm_header(h) == tnorm)
        except StopIteration:
            raise ValueError("指定的时间列 %r 不在表头中。" % time_col)
    else:
        tidx = None

    if seq_col is None:
        seq_col = detect_seq_col(base_headers)
    if seq_col is not None:
        snorm = _norm_header(seq_col)
        try:
            sidx = next(i for i, h in enumerate(base_headers) if _norm_header(h) == snorm)
        except StopIteration:
            raise ValueError("指定的序号列 %r 不在表头中。" % seq_col)
    else:
        sidx = 0 if ncol else None
        seq_col = base_headers[0] if ncol else None

    if tidx is not None and tidx == sidx:
        raise ValueError("时间列与序号列是同一列（%r），请重新选择。" % base_headers[tidx])
    if tidx is None:
        _log("警告：未识别到时间列，将按文件原始顺序合并（不排序）。")
    else:
        _log("排序依据：第 %d 列「%s」（%s）" %
             (tidx + 1, base_headers[tidx], "升序" if ascending else "降序"))
    _log("序号列：第 %d 列「%s」（将重编为 1..N）" %
         ((sidx + 1) if sidx is not None else 0, seq_col or "<无>"))

    # 3) 按时间排序（稳定排序：同时间保持原先后；无法解析的排在末尾）
    unparsed = 0
    if tidx is not None:
        decorated = []
        for i, r in enumerate(all_rows):
            k = parse_time_key(r[tidx] if tidx < len(r) else "")
            if k is None:
                unparsed += 1
            decorated.append((k, i, r))
        # 分两段：能解析的排前面，不能解析的排后面（各自保持稳定）
        parsed = [x for x in decorated if x[0] is not None]
        unparsed_items = [x for x in decorated if x[0] is None]
        parsed.sort(key=lambda x: (x[0], x[1]), reverse=not ascending)
        unparsed_items.sort(key=lambda x: x[1])
        all_rows = [x[2] for x in (parsed + unparsed_items)]
        if unparsed:
            _log("提示：%d 条时间无法解析，已排在末尾（原顺序）。" % unparsed)

    # 4) 重编序号 1..N
    if sidx is not None:
        for i, r in enumerate(all_rows, 1):
            r[sidx] = str(i)

    # 5) 写出
    out_dir = os.path.dirname(os.path.abspath(outpath))
    if out_dir and not os.path.isdir(out_dir):
        os.makedirs(out_dir, exist_ok=True)
    write_xlsx(outpath, [("合并流水", base_headers, all_rows)])

    _log("合并完成：%d 个文件 → %d 条流水，已按时间排序并重编序号。" %
         (len(paths), len(all_rows)))
    return {
        "files": len(paths),
        "rows": len(all_rows),
        "time_col": base_headers[tidx] if tidx is not None else None,
        "seq_col": seq_col,
        "unparsed": unparsed,
        "out": outpath,
        "per_file": per_file,
    }


def run(files, outdir, log=None):
    """便捷入口：files = [(path, label), ...]"""
    c = FlowCollider(log=log)
    for path, label in files:
        c.add_file(path, label)
    c.build()
    c.collide()
    c.export(outdir)
    return c


if __name__ == "__main__":
    # 命令行直跑入口：仅用于调试，正式使用请双击启动脚本运行图形界面。
    print("请通过“双击启动.bat”或“双击启动_无黑框.vbs”启动程序。")
