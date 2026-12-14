"""medisplit 纯逻辑核心:表头列定位与医保拆分计算。

不含任何 COM / GUI 依赖,可在任意平台测试;XFormz_zlh_v7.py 在 Windows 上调用。

业务规则:
- 医疗-单位长护 = 医保基数 × 0.1%(Decimal 四舍五入到分,禁用 float round,
  避免 10.995 被舍成 10.99)
- 医疗-单位基本 = 原始医疗-单位 − 医疗-单位长护(逐行拆分,两数之和恒等于原值)
"""
from decimal import Decimal, ROUND_HALF_UP
import re

LONG_CARE_RATE = Decimal("0.001")  # 长期护理险比例:医保基数的 0.1%
CENT = Decimal("0.01")
YEAR_MONTH_RE = re.compile(r"(\d{4})年(\d{2})月")


_UNIT_NAME_EXCLUDE_RE = re.compile(r"填报|时间|日期|审核|签字|签章|制表|合计|序号|编号|备注|工资表|发放表")
_DATE_LIKE_RE = re.compile(r"^[\d\s年月日：:./\-]+$")


def extract_unit_name(row2_values):
    """从工资表第 2 行(单位名称行)提取单位名;找不到返回 None。

    两级检索(第二行所有有值单元格):
    1. 优先找含「名称」的格(最可靠):
       - 同格:「名称：XXX」「单位名称：XXX」→ 取冒号后内容
       - 分格:「名称」单独一格,单位名在相邻右格 → 取右邻格(跳过前导冒号)
    2. 整行都没有「名称」字样时:在所有有值格中选**最长的文本格**,
       排除日期样式格(2026-07-14 等)、纯数值格及 填报/时间/审核/签字/制表/
       合计 等标签格。
    典型布局:口腔医院 B2='名称：吉林大学口腔医院...'、吉林大学A A2='单位名称：吉林大学A...'
    """
    vals = row2_values if isinstance(row2_values, list) else [row2_values]
    for i, v in enumerate(vals):
        if v is None:
            continue
        s = str(v)
        if "名称" in s:
            m = re.search(r"名称[：:]\s*(.*)", s)
            if m and m.group(1).strip():
                return m.group(1).strip()
            for j in (i + 1, i + 2):
                if 0 <= j < len(vals) and vals[j] is not None:
                    nv = str(vals[j]).strip().lstrip("：: ")
                    if nv:
                        return nv
    # 第二级:所有有值格里选最长文本(排除日期/纯数值/标签格)
    best = None
    for v in vals:
        if v is None:
            continue
        s = str(v).strip()
        if not s or is_number(v) or _DATE_LIKE_RE.match(s) or _UNIT_NAME_EXCLUDE_RE.search(s):
            continue
        if best is None or len(s) > len(best):
            best = s
    return best


def extract_year_month(row1_values, file_name=None):
    """提取「YYYY年MM月」;只在第 1 行(标题行)所有有值格里检索(用户口径)。

    第 1 行没有时,从输入文件名兜底;仍没有返回 ''。
    注意「2026-07-01」这类横杠日期不含「年月」,不会匹配。
    """
    vals = row1_values if isinstance(row1_values, list) else [row1_values]
    for v in vals:
        if v:
            m = YEAR_MONTH_RE.search(str(v))
            if m:
                return f"{m.group(1)}年{m.group(2)}月"
    if file_name:
        m = YEAR_MONTH_RE.search(file_name)
        if m:
            return f"{m.group(1)}年{m.group(2)}月"
    return ""


def is_number(val):
    """判断单元格值是否为数值(含字符串数字);bool 不算数值"""
    if isinstance(val, bool):
        return False
    if isinstance(val, (int, float)):
        return True
    if isinstance(val, str):
        try:
            float(val.strip())
            return True
        except ValueError:
            return False
    return False


def norm_header(val):
    """表头文本归一化:去除全部空白(含全角空格),统一全角横线为半角"""
    if val is None:
        return ""
    s = str(val)
    for ch in ("　", "　", " ", "\t", "\r", "\n"):
        s = s.replace(ch, "")
    for ch in ("－", "—", "–"):
        s = s.replace(ch, "-")
    return s.strip()


def find_medi_columns(header_rows, main_row_idx=0):
    """在三层表头的二维值表中定位「医保基数」「医疗-单位」「医疗-个人」列。

    header_rows: [主表头行值, 子表头行值, 第三层行值],即工资表第 3/4/5 行;
                 合并格非左上角单元格为 None(与 xlwings/openpyxl 批量读取一致)。
    main_row_idx: 主表头(含「医保基数」)在 header_rows 中的下标,默认 0。

    返回 (base_col, unit_col, person_col),1 起列号。

    匹配规则:主表头**精确等于**「医保基数」;子表头**精确等于**「医疗」且其下
    两层依次为「单位」「个人」。结构校验可排除「公务员医疗补助」(精确匹配不
    等于「医疗」,且其下无 单位/个人 子格)等相近表头——不可改为子串搜索。
    找不到抛 ValueError。
    """
    def cell(rowvals, col0):
        v = rowvals[col0] if rowvals and 0 <= col0 < len(rowvals) else None
        return norm_header(v)

    main = header_rows[main_row_idx] if main_row_idx < len(header_rows) else []
    sub = header_rows[main_row_idx + 1] if main_row_idx + 1 < len(header_rows) else []
    third = header_rows[main_row_idx + 2] if main_row_idx + 2 < len(header_rows) else []

    base_col = None
    for c in range(len(main)):
        if cell(main, c) == "医保基数":
            base_col = c + 1
            break
    if base_col is None:
        raise ValueError("未找到「医保基数」列")

    unit_col = None
    for c in range(len(sub)):
        if cell(sub, c) == "医疗" and cell(third, c) == "单位" and cell(third, c + 1) == "个人":
            unit_col = c + 1
            break
    if unit_col is None:
        raise ValueError("未找到「医疗(单位/个人)」表头组")
    return base_col, unit_col, unit_col + 1


def round_cent(value):
    """四舍五入到分(ROUND_HALF_UP);非数值返回 None。

    用于公式转数值:先取公式缓存计算结果,舍入到两位小数后写回原单元格,
    消除公式影响,后续删列/插列不再涉及公式引用平移。
    """
    if not is_number(value):
        return None
    return Decimal(str(value)).quantize(CENT, rounding=ROUND_HALF_UP)


def split_medi_amount(orig_value, base_value, rate=LONG_CARE_RATE):
    """拆分单个「医疗-单位」值,返回 (基本, 长护) Decimal。

    长护 = 医保基数 × rate(rate 为小数,默认 0.001 即 0.1%),ROUND_HALF_UP 到分;
    基数缺失/为 0 时长护记 0.00;基本 = 原值 − 长护,两数之和恒等于原值。
    例外(用户决策):原值为 0 → 当月无单位医疗缴费,两列各记 0.00,
    不按基数单独计长护(避免基本列出现负数)。
    """
    orig = Decimal(str(orig_value))
    if orig == 0:
        return Decimal("0.00"), Decimal("0.00")
    base = Decimal(str(base_value)) if is_number(base_value) else Decimal("0")
    care = (base * Decimal(str(rate))).quantize(CENT, rounding=ROUND_HALF_UP)
    if care < 0:
        care = Decimal("0.00")
    return orig - care, care


def build_split_plan(orig_values, base_values, rate=LONG_CARE_RATE):
    """逐行拆分。非数值(空行/文本)行跳过,保持原样。

    rate 为长护比例小数(默认 0.001 = 0.1%)。
    返回 [(下标i, 基本Decimal, 长护Decimal)],i 对应 orig_values 下标。
    """
    plan = []
    for i, orig in enumerate(orig_values):
        if not is_number(orig):
            continue
        base = base_values[i] if base_values and i < len(base_values) else None
        basic, care = split_medi_amount(orig, base, rate)
        plan.append((i, basic, care))
    return plan


def remap_hidden_columns(hidden_cols, deleted_cols, insert_at):
    """把处理前的隐藏列号映射到处理后的列号。

    hidden_cols: 处理前隐藏列号列表/集合(1 起)
    deleted_cols: 处理中被删除的列号(处理前坐标);无删除传空
    insert_at: 曾在该列位置插入过一列(删除后坐标,即新列占用的列号);无插入传 None
    返回 {原列号: 新列号};被删除的列不出现在结果中。

    口径:先按删除位移(原列号 - 前方被删列数),再按插入位移(>= 插入点则 +1)。
    """
    deleted = set(deleted_cols or [])
    out = {}
    for c in sorted(hidden_cols):
        if c in deleted:
            continue
        new_c = c - sum(1 for d in deleted if d < c)
        if insert_at is not None and new_c >= insert_at:
            new_c += 1
        out[c] = new_c
    return out


def rng_within_merge(rng_bounds, area_bounds):
    """判断一个区域是否完整落在某个既有合并区内(含恰好重合)。

    rng_bounds / area_bounds 均为 (首行, 首列, 末行, 末列),1 起、闭区间。
    返回 True 时调用方应跳过 merge 调用、只向合并区左上角写值:
    部分引擎(不同 WPS 版本)对「子集再合并」会隐式 UnMerge 大区再重建,
    合并区净结果不变,但会啃掉区域上下边缘的边框(实测:表头上沿线
    随 A2:N2 合并区整段消失);Excel 对子集合并本就是空操作,跳过与
    Excel 行为一致。
    """
    if not rng_bounds or not area_bounds:
        return False
    r1, c1, r2, c2 = rng_bounds
    a1, b1, a2, b2 = area_bounds
    return r1 >= a1 and c1 >= b1 and r2 <= a2 and c2 <= b2


def compute_merged_anchor_restore(cell_row, cell_col, merge_bounds, deleted_cols):
    """计算被删列上的合并单元格左上角锚点在删列后的恢复目标列。

    cell_row, cell_col: 当前单元格行列号(1 起)
    merge_bounds: 所在合并区 (首行, 首列, 末行, 末列)(1 起闭区间); 非合并格传 None
    deleted_cols: 被删除的列号集合/列表(1 起, 删列前坐标)

    返回删列后的目标列号(1 起); 无需恢复返回 None。

    口径:
    - 普通单列单元格(merge_bounds is None 或仅跨行不跨列 c1 == c2):
      返回 None, 随列彻底消失——绝不能把被删列的合计值(如「应纳税所得额」-2578510.64)
      写回覆盖左移过来的右侧相邻列(如「个人所得税」0.00)。
    - 横向跨列合并区(c2 > c1), 且 (cell_row, cell_col) 恰为合并区左上角(r1, c1),
      且删列后该合并区仍有剩余列存活:
      返回剩余合并区最左列删列后的新列号, 供恢复被 WPS/Excel 清空的合并区文字
      (如签名行「部长、分管副总签字：」、标题行、合计标签、分组表头)。
    - 若横向合并区所有列均被删除(无存活列): 返回 None, 不覆盖任何其他列。
    """
    if not merge_bounds:
        return None
    r1, c1, _r2, c2 = merge_bounds
    if c2 <= c1 or cell_row != r1 or cell_col != c1:
        return None
    deleted = set(deleted_cols or [])
    if c1 not in deleted:
        return None
    surviving = [col for col in range(c1, c2 + 1) if col not in deleted]
    if not surviving:
        return None
    first_surviving = surviving[0]
    return first_surviving - sum(1 for d in deleted if d < first_surviving)


def split_totals(orig_total, plan):
    """合计行拆分。长护合计 = 逐行舍入后的 Σ长护(sum-of-rounded);
    基本合计 = 原合计 − 长护合计(原合计为数值时,保持与原表口径一致);
    原合计缺失时退化为 Σ基本。返回 (基本合计, 长护合计) Decimal。
    """
    care_total = sum((care for _, _, care in plan), Decimal("0")).quantize(CENT)
    if is_number(orig_total):
        basic_total = Decimal(str(orig_total)) - care_total
    else:
        basic_total = sum((basic for _, basic, _ in plan), Decimal("0")).quantize(CENT)
    return basic_total, care_total
