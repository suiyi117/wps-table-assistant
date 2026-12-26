"""生成纯虚构的 WPS 实机测试多工作表工作簿（.xlsx），零第三方依赖。"""
import argparse
import datetime
import random
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parents[1]
DEFAULT_OUT = ROOT / "wps_实机测试样例.xlsx"
EPOCH = datetime.date(1899, 12, 30)


class DateCell:
    """表示需要写入真实 Excel 日期序列号的单元格。"""

    def __init__(self, year, month, day):
        self.serial = (datetime.date(year, month, day) - EPOCH).days


def col_letter(idx):
    """将从 1 开始的列号转换为 Excel 列字母。"""
    out = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        out.append(chr(65 + rem))
    return "".join(reversed(out))


class WorkbookWriter:
    """轻量级 OOXML (.xlsx) 写入器，支持字符串共享表、数字、日期和加粗表头。"""

    def __init__(self):
        self.sheets = []
        self.strings = []
        self.string_map = {}

    def intern(self, text):
        idx = self.string_map.get(text)
        if idx is None:
            idx = len(self.strings)
            self.string_map[text] = idx
            self.strings.append(text)
        return idx

    def add_sheet(self, name, rows, header_rows=()):
        header_set = set(header_rows)
        row_xml = []
        for r_idx, row in enumerate(rows, start=1):
            cells = []
            style_header = r_idx in header_set
            for c_idx, val in enumerate(row, start=1):
                if val is None or val == "":
                    continue
                ref = f"{col_letter(c_idx)}{r_idx}"
                if isinstance(val, DateCell):
                    cells.append(f'<c r="{ref}" s="1"><v>{val.serial}</v></c>')
                elif isinstance(val, (int, float)) and not isinstance(val, bool):
                    s_attr = ' s="2"' if style_header else ""
                    cells.append(f'<c r="{ref}"{s_attr}><v>{val}</v></c>')
                else:
                    s_idx = self.intern(str(val))
                    s_attr = ' s="2"' if style_header else ""
                    cells.append(f'<c r="{ref}" t="s"{s_attr}><v>{s_idx}</v></c>')
            if cells:
                row_xml.append(f'<row r="{r_idx}">{"".join(cells)}</row>')
            else:
                row_xml.append(f'<row r="{r_idx}"/>')
        xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<sheetData>{"".join(row_xml)}</sheetData>'
            "</worksheet>"
        )
        self.sheets.append((name, xml, len(rows)))

    def save(self, path):
        path = Path(path)
        content_types = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
            '<Default Extension="xml" ContentType="application/xml"/>',
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
            '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
        ]
        wb_sheets = []
        wb_rels = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
            '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
            '<Relationship Id="rIdStrings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>',
        ]
        for idx, (name, _, _) in enumerate(self.sheets, start=1):
            content_types.append(
                f'<Override PartName="/xl/worksheets/sheet{idx}.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            )
            wb_sheets.append(f'<sheet name="{escape(name)}" sheetId="{idx}" r:id="rId{idx}"/>')
            wb_rels.append(
                f'<Relationship Id="rId{idx}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                f'Target="worksheets/sheet{idx}.xml"/>'
            )
        content_types.append("</Types>")
        wb_rels.append("</Relationships>")

        workbook_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<sheets>{"".join(wb_sheets)}</sheets>'
            "</workbook>"
        )
        root_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>"
        )
        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>'
            '<fonts count="2">'
            '<font><sz val="11"/><name val="PingFang SC"/></font>'
            '<font><b/><sz val="11"/><name val="PingFang SC"/></font>'
            "</fonts>"
            '<fills count="2"><fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="gray125"/></fill></fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="3">'
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
            '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
            '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
            "</cellXfs>"
            "</styleSheet>"
        )
        si_parts = []
        for text in self.strings:
            escaped = escape(text)
            preserve = ' xml:space="preserve"' if (
                text.startswith(" ") or text.endswith(" ") or "\n" in text or "\t" in text
            ) else ""
            si_parts.append(f"<si><t{preserve}>{escaped}</t></si>")
        shared_strings_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            f'count="{len(self.strings)}" uniqueCount="{len(self.strings)}">'
            f'{"".join(si_parts)}</sst>'
        )

        with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", "".join(content_types))
            zf.writestr("_rels/.rels", root_rels)
            zf.writestr("xl/workbook.xml", workbook_xml)
            zf.writestr("xl/_rels/workbook.xml.rels", "".join(wb_rels))
            zf.writestr("xl/styles.xml", styles_xml)
            zf.writestr("xl/sharedStrings.xml", shared_strings_xml)
            for idx, (_, xml, _) in enumerate(self.sheets, start=1):
                zf.writestr(f"xl/worksheets/sheet{idx}.xml", xml)


def build_names_data():
    """构建 600+ 标准全称与 550+ 复杂待整理名称（纯虚构）。"""
    rng = random.Random(20261212)
    standards = [
        ("云城城市建设投资集团有限公司", "国有平台"),
        ("云城城投发展有限公司", "国有平台"),
        ("云城市人民政府办公室", "党政机关"),
        ("青河中路社区", "街道社区"),
        ("白榆市教育局", "党政机关"),
        ("青河西路社区", "街道社区"),
        ("云城建设投资集团有限公司", "国有平台"),
        ("中共云城市委员会办公室", "党政机关"),
        ("云杉建筑工程公司", "建筑企业"),
        ("海晏港A区保税物流中心", "园区物流"),
        ("星澜市第12中学", "学校"),
        ("明溪岭康宁（东区）服务中心", "公共服务"),
        ("松云湾冷链供应链管理有限公司", "民企物流"),
        ("霁林新材料科技股份有限公司", "高新民企"),
        ("长枫港远洋装备制造有限责任公司", "制造企业"),
        ("南屿生态环保工程分公司", "分支机构"),
        ("北槐生物医药研发有限公司", "医药企业"),
        ("白桦湾现代农业示范园区管委会", "园区管委会"),
        ("苍梧古镇文化保护开发中心", "事业单位"),
        ("听潮高新区集成电路产业园管委会", "园区管委会"),
        ("砚溪数字经济产业研究院", "科研院所"),
        ("鹿鸣体育运动学校", "学校"),
        ("临风市东兴社区", "同音对照"),
        ("临风市东星社区", "同音对照"),
        ("临风市财政局", "党政机关"),
        ("临风市卫生健康委员会", "党政机关"),
        ("临风市交通运输局", "党政机关"),
        ("临风市应急管理局", "党政机关"),
        ("临风市农业农村局", "党政机关"),
        ("临风市公共资源交易中心", "公共服务"),
        ("临风市政务服务中心", "公共服务"),
        ("临风市市场监督管理局", "党政机关"),
        ("临风市行政审批局", "党政机关"),
        ("临风市建设投资集团有限公司", "国有平台"),
        ("临风市民政局", "党政机关"),
        ("临风市人民政府办公室", "党政机关"),
    ]

    regions = [
        ("海晏", "市"), ("星澜", "市"), ("松云湾", "新区"), ("明溪岭", "县"),
        ("霁林", "市"), ("月桐", "区"), ("长枫港", "市"), ("南屿", "县"),
        ("新桥原", "经开区"), ("北槐", "市"), ("云河西", "区"), ("白桦湾", "市"),
        ("苍梧", "县"), ("听潮", "高新区"), ("砚溪", "市"), ("鹿鸣", "区"),
        ("栖霞湾", "县"), ("清源原", "示范区"),
    ]
    agencies = [
        ("人民政府办公室", "府办", "党政机关"),
        ("政府办公楼管理处", "政府办公楼管理处", "下属干扰"),
        ("政府办公室信息中心", "政府办信息中心", "下属干扰"),
        ("委员会办公室", "委办", "党政机关"),
        ("委办公室事务中心", "委办事务中心", "下属干扰"),
        ("人大常委会办公室", "人大办", "党政机关"),
        ("政协办公室", "政协办", "党政机关"),
        ("机构编制委员会办公室", "编办", "党政机关"),
        ("人民政府外事办公室", "外办", "党政机关"),
        ("发展和改革委员会", "发改委", "党政机关"),
        ("住房和城乡建设局", "住建局", "党政机关"),
        ("卫生健康委员会", "卫健委", "党政机关"),
        ("人力资源和社会保障局", "人社局", "党政机关"),
        ("自然资源和规划局", "自规局", "党政机关"),
        ("农业农村局", "农业农村局", "党政机关"),
        ("应急管理局", "应急局", "党政机关"),
        ("退役军人事务局", "退军事务局", "党政机关"),
        ("市场监督管理局", "市场监管局", "党政机关"),
        ("行政审批服务管理局", "审批局", "党政机关"),
        ("财政局", "财政局", "党政机关"),
        ("民政局", "民政局", "党政机关"),
        ("医疗保障局", "医保局", "党政机关"),
        ("文化广电和旅游局", "文旅广电局", "党政机关"),
        ("生态环境局", "生态环境局", "党政机关"),
        ("交通运输局", "交通局", "党政机关"),
        ("水务局", "水务局", "党政机关"),
        ("审计局", "审计局", "党政机关"),
        ("统计局", "统计局", "党政机关"),
        ("综合行政执法局", "执法局", "党政机关"),
        ("公安局交通管理大队", "交警队", "相关换词"),
        ("公安局交通警察支队", "交警支队", "党政机关"),
        ("教育体育局", "教体局", "党政机关"),
    ]
    services = [
        ("第一实验小学", "一实小", "学校"),
        ("第一中学", "一中", "学校"),
        ("职业技术学院", "职院", "学校"),
        ("第一人民医院", "一院", "医疗"),
        ("第二人民医院", "二院", "医疗"),
        ("中医院", "中医院", "医疗"),
        ("疾病预防控制中心", "疾控中心", "医疗"),
        ("妇幼保健院", "妇幼院", "医疗"),
        ("住房公积金管理中心", "公积金中心", "公共服务"),
        ("公共资源交易中心", "公资交易中心", "公共服务"),
        ("政务服务中心", "政务中心", "公共服务"),
        ("总工会", "总工会", "群团"),
        ("妇女联合会", "妇联", "群团"),
        ("残疾人联合会", "残联", "群团"),
        ("科学技术协会", "科协", "群团"),
        ("东兴中路社区居民委员会", "东中社区", "歧义社区"),
        ("东兴中街社区居民委员会", "东中社区", "歧义社区"),
        ("南湖西路社区", "南西社区", "街道社区"),
        ("梧桐大街街道办事处", "梧桐街道办", "街道社区"),
        ("翠微北街社区党群服务中心", "翠微社区中心", "街道社区"),
    ]
    corps = [
        ("城市建设投资集团有限公司", "城投", "国有平台"),
        ("建设投资集团有限公司", "建投", "国有平台"),
        ("建投工程监理有限公司", "建投监理", "字号近似"),
        ("建投物业服务有限公司", "建投物业", "字号近似"),
        ("交通投资集团有限公司", "交投", "国有平台"),
        ("水务投资有限责任公司", "水投", "国有平台"),
        ("产业投资股份有限公司", "产投", "国有平台"),
        ("产投融资担保有限公司", "产投担保", "字号近似"),
        ("文化旅游投资有限公司", "文旅投", "国有平台"),
        ("农业发展投资有限公司", "农投", "国有平台"),
        ("能源投资集团有限公司", "能投", "国有平台"),
        ("建筑工程有限公司", "建筑公司", "省略词"),
        ("城乡规划设计研究院", "规划院", "科研院所"),
        ("质量检验检测中心", "质检中心", "公共服务"),
    ]

    pool_inputs = []
    for idx, (area, level) in enumerate(regions):
        prefix = area + level
        for j in range(15):
            full_s, short_s, cat = agencies[(j * 3 + idx) % len(agencies)]
            name = ("中共" if full_s == "委员会办公室" else "") + prefix + full_s
            standards.append((name, cat))
            if short_s in ("府办", "委办"):
                short_s = level[-1] + short_s
            pool_inputs.append((area + short_s, f"第{(idx % 4) + 1}批", cat))
        for j in range(10):
            full_s, short_s, cat = services[(j * 2 + idx) % len(services)]
            standards.append((prefix + full_s, cat))
            pool_inputs.append((area + short_s, f"第{(idx % 4) + 1}批", cat))
        for j in range(8):
            full_s, short_s, cat = corps[(j * 3 + idx) % len(corps)]
            standards.append((area + full_s, cat))
            pool_inputs.append((area + short_s, f"第{(idx % 4) + 1}批", cat))
        # 原文一致、空格、错字、表外与空行
        pool_inputs.append((prefix + "财政局", "复核批", "原文一致"))
        pool_inputs.append((f"{area}　{level}　财政局", "复核批", "全角空格规范化"))
        pool_inputs.append((area + "市财正局", "异常批", "规则错字"))
        pool_inputs.append((area + "云帆商贸公司", "补充批", "表外未找到"))
        if idx % 3 == 0:
            pool_inputs.append(("", "空行批", "中间空行"))

    # 在标准库中穿插少量空行与重复项以验证健壮性
    standards.extend([
        ("", "空白标准行"),
        ("海晏建设投资集团有限公司", "重复标准行"),
        ("海晏建投工程监理有限公司", "字号近似"),
        ("星澜城市建设投资集团有限公司", "国有平台"),
        ("星澜城投发展有限公司", "字号近似"),
        ("松云湾新区东兴中路社区居民委员会", "歧义社区"),
        ("松云湾新区东兴中街社区居民委员会", "歧义社区"),
        ("明溪岭县人民政府办公室", "党政机关"),
        ("海晏市教育局", "党政机关"),
        ("星澜市公安局交通管理大队", "党政机关"),
        ("明溪岭县财政局", "党政机关"),
        ("南屿县民政局", "党政机关"),
        ("", "空白标准行"),
        ("星澜市住房和城乡建设局", "重复标准行"),
    ])

    # 开头 16 行高密度核心验收
    head_inputs = [
        ("云城城投", "验收批", "同简称拆行异选1"),
        ("云城城投", "验收批", "同简称拆行异选2"),
        ("远帆公司", "验收批", "表外手填/保留/另选"),
        ("青中社区", "验收批", "同名复用1"),
        ("云城市府办", "验收批", "跳字简称"),
        ("白榆市教玉局", "验收批", "同音错字风险"),
        ("青中社区", "验收批", "同名复用2"),
        ("青河中路社区", "验收批", "原文一致"),
        ("", "验收批", "中间空行"),
        ("云城建投", "验收批", "带城市建投"),
        ("云城市委办", "验收批", "带城市委办"),
        ("青西社区", "验收批", "社区简称"),
        ("云城 建 投", "验收批", "空格规范化"),
        ("云城\u200b城投发展有限公司", "验收批", "零宽空格规范化"),
        ("青河钟路社区", "验收批", "规则错字"),
        ("青中", "验收批", "短简称"),
    ]

    special_inputs = [
        ("云杉建筑公司", "特例批", "省略词"),
        ("海晏港ａ区保税物流中心", "特例批", "全角字母规范化"),
        ("明溪岭康宁(东区)服务中心", "特例批", "半角括号规范化"),
        ("海晏市教委", "特例批", "相关机构换词"),
        ("星澜市交警队", "特例批", "相关机构换词"),
        ("明溪岭县财正局", "特例批", "规则错字"),
        ("南屿县民正局", "特例批", "规则错字"),
        ("临风市正务服务中心", "特例批", "规则错字"),
        ("临风建没投资", "特例批", "规则错字"),
        ("临风市场监度管理局", "特例批", "规则错字"),
        ("临风行政审披局", "特例批", "规则错字"),
        ("临风市政付办", "特例批", "规则错字"),
        ("临风市卫生健抗委员会", "特例批", "拼音同音错字"),
        ("临风市交同运输局", "特例批", "拼音同音错字"),
        ("临风市应级管理局", "特例批", "拼音同音错字"),
        ("临风市农叶农村局", "特例批", "拼音同音错字"),
        ("临风市公工资源交易中心", "特例批", "拼音同音错字"),
        ("临风市政物服务中心", "特例批", "拼音同音错字"),
        ("临风市东新社区", "特例批", "同音异名风险反例"),
        ("星途冷链物流", "特例批", "表外未找到"),
        ("晨曦新能源科技", "特例批", "表外未找到"),
        ("海鸥建材商行", "特例批", "表外未找到"),
        ("建投", "特例批", "泛称防误荐"),
        ("投资公司", "特例批", "泛称防误荐"),
        ("办公室", "特例批", "泛称防误荐"),
        ("市局", "特例批", "泛称防误荐"),
        ("县中心", "特例批", "泛称防误荐"),
        ("社区", "特例批", "泛称防误荐"),
        ("=海晏建工", "安全批", "公式首字符转义"),
        ("+星澜物流", "安全批", "加号首字符转义"),
        ("-松云科技", "安全批", "减号首字符转义"),
        ("@明溪物业", "安全批", "At首字符转义"),
        ("\"双引号单位\"", "安全批", "双引号首字符转义"),
    ]
    for _ in range(15):
        pool_inputs.append(("海晏建投", "高频批", "跨页重复15次"))
    for _ in range(12):
        pool_inputs.append(("松云湾东中社区", "高频批", "跨页歧义重复12次"))
    for _ in range(10):
        pool_inputs.append(("明溪岭县府办", "高频批", "跨页重复10次"))
    pool_inputs.extend(special_inputs)
    rng.shuffle(pool_inputs)

    all_inputs = head_inputs + pool_inputs + [
        ("", "末尾批", "末尾空行1（选区请包含此行）"),
        ("", "末尾批", "末尾空行2（选区请包含此行）"),
    ]
    return standards, all_inputs


def build_notice_and_error_sheet():
    """构建整段通知（3 段复杂虚构文本）及异常选区测试块。"""
    notice1 = (
        "关于召开年度项目推进会的通知：请青中、青西社区、云城市委办、云城市府办、"
        "云城建投、云城城投、云杉建筑公司、白榆市教玉局、海晏建投和明溪岭康宁（东区）服务中心，"
        "以及星澜市交警队、远帆公司派员于周五上午九时参会，请勿缺席。"
    )
    notice2 = (
        "【联合督查通知】本次抽查分三组开展：\n"
        "第一组对接海晏市教委、海晏港ａ区保税物流中心、海晏建投、星澜城投及星澜市第12中学；\n"
        "第二组对接松云湾东中社区、松云湾冷链供应链管理有限公司、明溪岭县府办、明溪岭县财正局、南屿县民正局；\n"
        "第三组对接临风市卫生健抗委员会、临风市交同运输局、临风市应级管理局、临风市公工资源交易中心、"
        "临风市政务服务中心、临风市东兴社区、临风市东新社区、云杉建筑公司和星途冷链物流（含下属分站）。\n"
        "以上单位（含重复列示的海晏建投、云杉建筑公司）请提前备好台账。"
    )
    notice3 = (
        "说明：以下文本含标点且本身为名称一部分，适合测试「按原文逐行匹配」：\n"
        "青河中路社区（第一片区，东侧）\n"
        "\n"
        "云城建设投资集团有限公司，筹备组"
    )
    return [
        ["场景", "内容（复制 B 列单元格粘贴到「待匹配名称」）", "验证要点"],
        ["通知 1 · 经典列举", notice1, "顿号/逗号/和/以及/括号，约 12 家，含同音错字与表外单位"],
        ["通知 2 · 复杂多段", notice2, "分号/换行分段/重复单位/全角字母/错字/同音反例/括号注释，约 21 家"],
        ["通知 3 · 逐行边界", notice3, "测试取消拆分，点击「按原文逐行匹配」并保留中间空行"],
        [],
        ["异常选区测试块", "列1（测多列/换行）", "列2（测多列拒绝）"],
        ["1. 多列拒绝", "选 B7:C9 点读取选区", "应提示只选一列"],
        ["2. 正常行", "云城城投", "第二列干扰"],
        ["3. 单元格含换行", "第一行\n第二行", "单选 B9 点读取应提示不支持换行"],
        ["4. 全空列测试", "", "单选 D7:D10 点读取应提示列为空"],
    ]


def build_boundary_sheet():
    """构建 10,001 行边界压力测试工作表。"""
    rows = [["边界单列_第1行（测名称标准化 A1:A10000 通过 / A1:A10001 拒绝）", "", "姓名", "单位", "提取列"]]
    for i in range(2, 10002):
        rows.append([f"虚构边界单位{i:05d}", "", f"边界人{i:05d}", "青川市财政局", i - 1])
    return rows


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("-o", "--output", default=str(DEFAULT_OUT), help="输出 .xlsx 文件路径")
    args = parser.parse_args()

    standards, name_inputs = build_names_data()
    notice_rows = build_notice_and_error_sheet()
    boundary_rows = build_boundary_sheet()

    std_end = len(standards) + 1
    inp_end = len(name_inputs) + 3

    guide_rows = [
        ["WPS 表格助手 v0.6 · 实机测试工作簿说明（全部为虚构数据）", "", "", ""],
        ["工作表", "对应入口", "推荐选区", "核心测试点"],
        ["标准_清单库", "规范整理 → 内容标准化", f"A1:A{std_end}（勾选首行表头）", f"共 {len(standards)} 行标准清单，含多地区机构、近似字号、空行与重复项"],
        ["标准_待整理上报", "规范整理 → 内容标准化", f"B3:B{inp_end}（勾选首行表头）", f"共 {len(name_inputs)} 行，核对后直接点「写入右侧空白列」并测顶部「撤回写入」"],
        ["标准_通知与异常", "规范整理 → 内容标准化", "复制 B2/B3/B4 粘贴；或选 B7:C9 / B9 / D7:D10", "3 段通知提取；多列、含换行、空列错误拦截"],
        ["清洗_脏数据样例", "规范整理 → 数据清洗", "A1:E7（勾选首行表头）", "自动扫描全角空格、零宽字符、单元格换行、全角数字、零点/非零点时间戳、歧义日期、全角横杠电话与工号防误判，写入空白列"],
        ["公式_待查名单", "公式关联 → 跨表匹配", "A1:C10（整表选列或逐列拾取）", "覆盖 18 位身份证防截断、前导零 001 vs 1、字面 A*B、数字 0、重名多条待核实、未找到、空白返回值与扩展行实时联动"],
        ["公式_来源通讯录", "公式关联 → 跨表匹配", "A1:D13", "作为跨表匹配来源表；写完公式后可修改本表测试原表实时重算，并测试「高亮异常」「公式转纯值」「撤回写入」"],
        ["核对_表A基准", "公式关联 → 双向核对", "A1:D7（勾选首行表头）", "配置姓名+单位为身份字段、职务+补贴为比较字段，验证双表原位公式、空值 vs 0 差异、汇总块与一键整批撤回"],
        ["核对_表B对照", "公式关联 → 双向核对", "A1:D8（勾选首行表头）", "含重复行、仅B表新增、职务与补贴变化及缺项；修改任意行观察两表状态实时变化"],
        ["边界_10001行", "跨表匹配 / 内容标准化", "跨表匹配可测整列 10,001 行；内容标准化测 10,000 通过 / 10,001 拒绝", "验证公式工具突破 1 万行限制与内容标准化 1 万行保护上限"],
    ]

    std_sheet = [["标准清单", "分类说明"]] + [[n, c] for n, c in standards]
    inp_sheet = [
        ["内容标准化实机测试表（数据从第 4 行开始，可勾选「首行为表头」从 B3 开始选取）", "", "", "", ""],
        ["操作：在「标准_清单库」读取标准清单，再切回本表选 B3:B" + str(inp_end) + " 读取，核对后点「写入右侧空白列」", "", "", "", ""],
        ["序号", "上报内容", "所属批次", "场景说明", ""],
    ] + [[idx, name, batch, tag, ""] for idx, (name, batch, tag) in enumerate(name_inputs, start=1)]

    wb = WorkbookWriter()
    wb.add_sheet("说明与步骤", guide_rows, header_rows=(1, 2))
    wb.add_sheet("标准_清单库", std_sheet, header_rows=(1,))
    wb.add_sheet("标准_待整理上报", inp_sheet, header_rows=(1, 3))
    wb.add_sheet("标准_通知与异常", notice_rows, header_rows=(1, 6))
    wb.add_sheet("清洗_脏数据样例", [
        ["姓名", "报到日期", "联系电话", "工号", "备注"],
        ["张　桐", "2026.12.1", "010 0000 0000", "40001", "正常"],
        ["林\u200b禾 ", "2026-12-01 00:00:00", "１３８００００１１１１", "40002", "零点时间戳+全角数字"],
        ["方宁\n（代）", "2026/12/1 14:30:00", "010－8888—9999", "40003", "保留中文括号与具体时间"],
        ["周岚", "03/04/05", "1012345678", "40004", "歧义日期+疑似缺前导零"],
        ["陈星", DateCell(2026, 12, 5), "139 0000 2222", "40005", "Excel日期序列"],
        ["吴悠", "2024．2．29", "137-0000-3333", "40006", "闰年+全角点"],
    ], header_rows=(1,))
    wb.add_sheet("公式_待查名单", [
        ["证件或编号", "姓名", "部门"],
        ["110101199001011234", "张伟", "甲局"],
        ["110101199001011235", "李明", "甲局"],
        ["001", "王芳", "乙局"],
        [1, "赵云", "乙局"],
        ["A*B", "林禾", "丙局"],
        [0, "周岚", "丁局"],
        ["EMPTY_RET", "方宁", "戊局"],
        ["ZERO_RET", "陈星", "戊局"],
        ["NOT_FOUND", "吴悠", "己局"],
    ], header_rows=(1,))
    wb.add_sheet("公式_来源通讯录", [
        ["证件或编号", "姓名", "职务", "积分"],
        ["110101199001011234", "张伟", "主任", 100],
        ["110101199001011235", "李明", "科长", 90],
        ["001", "王芳", "带前导零", 80],
        [1, "赵云", "纯数字1", 70],
        ["A*B", "林禾", "字面星号", 60],
        ["AxxxB", "林禾2", "不应被通配符命中", 50],
        [0, "周岚", "零号键值", 40],
        ["EMPTY_RET", "方宁", "", 30],
        ["ZERO_RET", "陈星", 0, 0],
        ["001", "王芳", "重复记录2", 85],
    ], header_rows=(1,))
    wb.add_sheet("核对_表A基准", [
        ["姓名", "单位", "职务", "补贴"],
        ["张桐", "青川市教育局", "科员", 0],
        ["林禾", "甲局", "主任", 500],
        ["方宁", "乙局", "科员", ""],
        ["周岚", "丙局", "科员", 200],
        ["同人", "丁局", "科员", 100],
        ["同人", "丁局", "科员", 100],
    ], header_rows=(1,))
    wb.add_sheet("核对_表B对照", [
        ["姓名", "单位", "职务", "补贴"],
        ["张桐", "青川市教育局", "科员", 0],
        ["林禾", "甲局", "主任", 500],
        ["林禾", "甲局", "主任", 500],
        ["方宁", "乙局", "主任", 0],
        ["同人", "丁局", "科员", 100],
        ["陈星", "戊局", "科员", 300],
        ["", "己局", "科员", 0],
    ], header_rows=(1,))
    wb.add_sheet("边界_10001行", boundary_rows, header_rows=(1,))
    wb.save(args.output)

    print(f"已生成 {args.output}")
    for name, _, count in wb.sheets:
        print(f"  - {name}: {count} 行")


if __name__ == "__main__":
    main()
