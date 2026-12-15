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


def build_match_data():
    """构建跨表匹配（姓名+单位联合核对）的待查名单、来源名单和单位别名。"""
    rng = random.Random(20261213)
    units = [
        ("青川市人力资源和社会保障局", ["市人社局", "青川人社", "人社局"]),
        ("青川市财政局", ["市财政局", "青川财政"]),
        ("青川市教育局", ["市教育局", "青川教局"]),
        ("青川市住房和城乡建设局", ["市住建局", "住建局"]),
        ("青川市卫生健康委员会", ["市卫健委", "卫健委"]),
        ("青川市发展和改革委员会", ["市发改委", "发改委"]),
        ("青川市交通运输局", ["市交通局", "交通局"]),
        ("青川市市场监督管理局", ["市市场监管局", "市监局"]),
        ("青川市农业农村局", ["市农业局", "农业农村局"]),
        ("青川市自然资源和规划局", ["市自规局", "自规局"]),
        ("青川市应急管理局", ["市应急局", "应急局"]),
        ("青川市生态环境局", ["市生态局", "环保局"]),
        ("青川市民政局", ["市民政局", "民政局"]),
        ("青川市水务局", ["市水务局", "水务局"]),
        ("青川市审计局", ["市审计局", "审计局"]),
        ("青川市统计局", ["市统计局", "统计局"]),
        ("青川市医疗保障局", ["市医保局", "医保局"]),
        ("青川市退役军人事务局", ["市退役军人局", "退军局"]),
        ("青川市文化广电和旅游局", ["市文旅局", "文旅广电局"]),
        ("青川市行政审批服务管理局", ["市审批局", "审批局"]),
        ("青川市人民政府办公室", ["市府办", "市政府办"]),
        ("中共青川市委员会办公室", ["市委办", "青川市委办"]),
        ("青川城市建设投资集团有限公司", ["青川城投", "市城投"]),
        ("青川建设投资集团有限公司", ["青川建投", "市建投"]),
        ("青川交通投资集团有限公司", ["青川交投", "市交投"]),
        ("青川水务投资有限责任公司", ["青川水投", "市水投"]),
    ]

    surnames = ["张", "李", "王", "赵", "陈", "林", "周", "吴", "郑", "孙", "马", "朱", "胡", "郭", "何", "高", "罗", "梁", "宋", "唐", "许", "韩", "冯", "邓"]
    given = ["桐", "禾", "宁", "岚", "星", "明", "伟", "芳", "云", "敏", "磊", "静", "浩", "雪", "晨", "远", "清", "川", "阳", "博", "欣", "宇", "然", "涵", "峰", "颖", "航", "琳"]
    roles = ["科员", "副主任科员", "主任科员", "副科长", "科长", "副处长", "处长", "副主任", "主任", "专员", "工程师", "会计师"]

    # 来源名单：刻意打乱列序 [职务或编码, 联系电话, 姓名, 单位, 入职日期, 津贴基数]
    source_rows = [["职务或编码", "联系电话", "姓名", "单位", "入职日期", "津贴基数"]]
    # 待查名单：列序 [编号, 单位, 姓名, 上报日期, 备注]
    target_rows = [["编号", "单位", "姓名", "上报日期", "备注"]]

    # 核心验收行：0、前导零、空返回值、别名匹配、唯一匹配、25条候选分页、未找到、缺项、公式首字符
    source_rows.extend([
        ["主任", "01000000000", "张伟", "青川市人力资源和社会保障局", DateCell(2020, 3, 15), 1200],
        ["科员", "01000000001", "张伟", "青川市财政局", DateCell(2021, 5, 10), 800],
        [0, "007", "李明", "青川市财政局", DateCell(2019, 8, 1), 0],
        ["", "01000000009", "周岚", "青川市教育局", DateCell(2022, 11, 20), 600],
        ["=1+1", "+86-13800000000", "林禾", "青川市住房和城乡建设局", DateCell(2023, 1, 9), 500],
        ["-200", "@总办", "方宁", "青川市卫生健康委员会", DateCell(2024, 6, 30), 400],
        ["\"重点保障\"", "01000000012", "陈星", "青川市发展和改革委员会", DateCell(2025, 2, 14), 900],
        ["无姓名占位", "01000000099", "", "青川市财政局", DateCell(2020, 1, 1), 0],
        ["无单位占位", "01000000098", "缺单位人", "", DateCell(2020, 1, 2), 0],
        [],  # 来源中间空行
    ])

    # 25 条「王芳 / 青川市人力资源和社会保障局(及别名)」用于实测分页（1-20 / 25）
    for k in range(1, 26):
        unit_label = "市人社局" if k % 2 == 0 else "青川市人力资源和社会保障局"
        source_rows.append([
            f"专班成员-{k:02d}",
            f"0100000{k:04d}",
            "王芳",
            unit_label,
            DateCell(2020 + (k % 6), (k % 12) + 1, (k % 27) + 1),
            k * 100,
        ])

    target_rows.extend([
        ["T001", "市人社局", "张　伟", DateCell(2026, 12, 1), "别名+全角空格"],
        ["T002", "青川市财政局", "李明", DateCell(2026, 12, 1), "唯一命中，返回值为数字0"],
        ["T003", "市人社局", "王芳", DateCell(2026, 12, 2), "25条候选，测分页与前10截断"],
        ["T004", "市教育局", "周\u200b岚", DateCell(2026, 12, 2), "零宽空格，空返回值仍唯一命中"],
        ["T005", "市住建局", "林禾", DateCell(2026, 12, 3), "返回值含公式前缀=1+1"],
        ["T006", "卫健委", "方宁", DateCell(2026, 12, 3), "返回值含-200"],
        ["T007", "发改委", "陈星", DateCell(2026, 12, 4), "返回值含双引号"],
        ["T008", "市教育局", "赵云", DateCell(2026, 12, 4), "未找到"],
        ["T009", "市财政局", "", DateCell(2026, 12, 5), "缺少姓名"],
        ["T010", "", "孙敏", DateCell(2026, 12, 5), "缺少单位"],
        [],  # 待查中间空行
        ["T011", "=测试单位", "+测试人", DateCell(2026, 12, 6), "待查自身含公式前缀"],
    ])

    # 批量生成多样化人员，覆盖唯一匹配、别名匹配、2-4条多命中、未找到、缺项
    used_pairs = set()
    seq = 12
    for idx in range(190):
        name = surnames[idx % len(surnames)] + given[(idx * 5 + 3) % len(given)]
        if idx >= 48:
            name += given[(idx * 3 + 1) % len(given)]
        std_unit, alias_list = units[idx % len(units)]
        if (name, std_unit) in used_pairs:
            continue
        used_pairs.add((name, std_unit))
        role = roles[idx % len(roles)]
        if idx % 17 == 0:
            role = 0
        elif idx % 19 == 0:
            role = f"00{idx}"
        elif idx % 23 == 0:
            role = ""
        phone = f"0108{idx:07d}"
        dt = DateCell(2018 + (idx % 8), (idx % 12) + 1, (idx % 28) + 1)
        source_rows.append([role, phone, name, std_unit, dt, (idx % 10) * 150])

        # 每 15 条制造一条 2~3 条重复候选
        if idx % 15 == 0:
            source_rows.append([
                roles[(idx + 3) % len(roles)],
                f"0109{idx:07d}",
                name,
                alias_list[0],
                DateCell(2025, (idx % 12) + 1, 15),
                300,
            ])

        # 按比例放入待查表
        if idx < 155:
            if idx % 11 == 0:
                t_unit = alias_list[idx % len(alias_list)]
                note = "别名匹配"
            elif idx % 15 == 0:
                t_unit = std_unit
                note = "多条待核实"
            else:
                t_unit = std_unit
                note = "唯一匹配"
            t_name = f" {name} " if idx % 13 == 0 else name
            target_rows.append([f"T{seq:03d}", t_unit, t_name, DateCell(2026, 12, (idx % 12) + 1), note])
            seq += 1
            if idx % 31 == 0:
                target_rows.append([])

    # 补充未找到与缺项记录
    for k in range(12):
        target_rows.append([f"T{seq:03d}", units[k % len(units)][1][0], f"虚构未报{k + 1}", DateCell(2026, 12, 10), "未找到"])
        seq += 1
    for k in range(4):
        target_rows.append([f"T{seq:03d}", units[k][0] if k % 2 == 0 else "", "" if k % 2 == 0 else f"缺单位{k + 1}", DateCell(2026, 12, 11), "缺少姓名或单位"])
        seq += 1

    # 右侧 H1:J3 放含换行异常选区测试块
    source_rows[0].extend(["", "异常姓名(含换行测试)", "异常单位", "异常职务"])
    source_rows[1].extend(["", "正常人", "青川市财政局", "科员"])
    source_rows[2].extend(["", "换行\n姓名", "青川市财政局", "含换行应拒绝读取"])

    alias_rows = [[std] + al for std, al in units]
    alias_rows.extend([
        [],
        [],
        ["青川市财政局", "冲突简称测试"],
        ["青川市教育局", "冲突简称测试"],
    ])
    return target_rows, source_rows, alias_rows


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
    target_rows, source_rows, alias_rows = build_match_data()
    notice_rows = build_notice_and_error_sheet()
    boundary_rows = build_boundary_sheet()

    std_end = len(standards) + 1
    inp_end = len(name_inputs) + 3
    tgt_end = len(target_rows)
    src_end = len(source_rows)
    ali_normal_end = len(alias_rows) - 4

    guide_rows = [
        ["WPS 表格助手 · 实机测试工作簿说明（全部为虚构数据）", "", "", ""],
        ["工作表", "对应入口", "推荐选区（不含表头请按注记）", "核心测试点"],
        ["名称_标准全称库", "表格助手 → 名称标准化", f"A2:A{std_end}", f"共 {len(standards)} 行标准库，含 18 地区多类机构、近似字号、空行与重复项"],
        ["名称_待整理上报", "表格助手 → 名称标准化", f"B4:B{inp_end}", f"共 {len(name_inputs)} 行（从第 4 行起），覆盖跨页翻页、同简称异选、复用、错字、同音、公式转义、末尾 2 空行；E4 起留空用于粘回对照"],
        ["名称_通知与异常", "表格助手 → 名称标准化", "复制 B2/B3/B4 粘贴；或选 B7:C9 / B9 / D7:D10", "3 段复杂度递增通知提取；多列、含换行单元格、空列错误拦截"],
        ["核对_待查名单", "表格助手 → 跨表匹配", f"A1:E{tgt_end}（勾选首行为表头）", f"共 {tgt_end - 1} 行，列序与来源不同，含 5 种状态、空格/零宽空格、空行、公式首字符"],
        ["核对_来源名单", "表格助手 → 跨表匹配", f"A1:F{src_end}（勾选首行为表头）", f"共 {src_end - 1} 行，含数字 0、前导零文本、Excel 日期、空提取值、25 条王芳分页；H1:J3 测含换行拒绝"],
        ["核对_单位别名", "表格助手 → 跨表匹配", f"复制 A1:D{ali_normal_end} 粘贴（不含表头）", f"{ali_normal_end} 行一对多别名；底部两行用于测别名冲突报错"],
        ["边界_10001行", "名称标准化 / 跨表匹配", "A1:A10000 与 A1:A10001；C1:E10000 与 C1:E10001", "验证 10,000 行上限通过、10,001 行拒绝"],
        ["汇总_甲/乙/丙单位", "表格助手 → 表格汇总", "点击「读取当前工作簿工作表」勾选 3 表", "联合验收样例：标准模板、调换列序与异构表头「人员/部门/岗位」"],
        ["清洗_四类字段", "表格助手 → 数据清洗", "A1:D5（勾选首行为表头）", "覆盖姓名全角空格、单位简称、日期歧义 03/04/05 与电话保文本"],
        ["核对_应报/实报名单", "表格助手 → 双向核对", "分别选两表 A1:C5 / A1:C7", "验证未报名、新增待确认、职务变化、疑似重复报名与缺项"],
    ]

    std_sheet = [["标准全称（选 A2 起）", "分类说明"]] + [[n, c] for n, c in standards]
    inp_sheet = [
        ["名称匹配实机测试表（数据从第 4 行开始，用于核对原始行号与末尾空行）", "", "", "", ""],
        ["操作：先切到「名称_标准全称库」选 A2:A" + str(std_end) + " 读取，再切回本表选 B4:B" + str(inp_end) + " 读取；复制结果后可粘贴到 E4 对照", "", "", "", ""],
        ["序号", "上报单位名称（目标单列）", "所属批次", "场景说明", "粘贴复制结果区（留空）"],
    ] + [[idx, name, batch, tag, ""] for idx, (name, batch, tag) in enumerate(name_inputs, start=1)]

    wb = WorkbookWriter()
    wb.add_sheet("说明与步骤", guide_rows, header_rows=(1, 2))
    wb.add_sheet("名称_标准全称库", std_sheet, header_rows=(1,))
    wb.add_sheet("名称_待整理上报", inp_sheet, header_rows=(1, 3))
    wb.add_sheet("名称_通知与异常", notice_rows, header_rows=(1, 6))
    wb.add_sheet("核对_待查名单", target_rows, header_rows=(1,))
    wb.add_sheet("核对_来源名单", source_rows, header_rows=(1,))
    wb.add_sheet("核对_单位别名", alias_rows)
    wb.add_sheet("边界_10001行", boundary_rows, header_rows=(1,))
    wb.add_sheet("汇总_甲单位", [["姓名", "单位", "职务"], ["张　桐", "青川教局", "科员"]], header_rows=(1,))
    wb.add_sheet("汇总_乙单位", [["职务", "单位", "姓名"], ["主任", "甲局", "林禾"], ["主任", "甲局", "林禾"]], header_rows=(1,))
    wb.add_sheet("汇总_丙单位", [["人员", "部门", "岗位"], ["方宁", "乙局", "主任"], ["陈星", "丁局", "科员"]], header_rows=(1,))
    wb.add_sheet("清洗_四类字段", [
        ["姓名", "单位", "报到日期", "联系电话"],
        ["张　桐", "青川教局", "2026.12.1", "010 0000 0000"],
        ["林禾", "云城市府办", "03/04/05", "1012345678"],
        ["方宁", "青川市教育局", "2026年12月5日", "138 0000 0000"],
    ], header_rows=(1,))
    wb.add_sheet("核对_应报名单", [
        ["姓名", "单位", "职务"],
        ["张桐", "青川市教育局", "科员"],
        ["林禾", "甲局", "主任"],
        ["方宁", "乙局", "科员"],
        ["周岚", "丙局", "科员"],
    ], header_rows=(1,))
    wb.add_sheet("核对_实报名单", [
        ["姓名", "单位", "职务"],
        ["张桐", "青川市教育局", "科员"],
        ["林禾", "甲局", "主任"],
        ["林禾", "甲局", "主任"],
        ["方宁", "乙局", "主任"],
        ["陈星", "丁局", "科员"],
        ["", "乙局", "科员"],
    ], header_rows=(1,))
    wb.save(args.output)

    print(f"已生成 {args.output}")
    for name, _, count in wb.sheets:
        print(f"  - {name}: {count} 行")


if __name__ == "__main__":
    main()
