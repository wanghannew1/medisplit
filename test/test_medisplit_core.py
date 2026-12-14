"""medisplit_core 单元测试:表头列定位 + 拆分计算。

fixture 按两份真实工资表的三层表头构造:
- 口腔医院布局:31 列,医保基数=N(14),医疗=U4:V4(21/22)
- 吉林大学A布局:36 列,医保基数=P(16),医疗=W4:X4(23/24),
  另有「公务员医疗补助」竖向合并(27 行4锚点,行5 无子格)
合并格在批量读取下非左上角单元格为 None。
"""
import pytest
from decimal import Decimal

from medisplit_core import (
    LONG_CARE_RATE,
    build_split_plan,
    compute_merged_anchor_restore,
    extract_unit_name,
    extract_year_month,
    find_medi_columns,
    is_number,
    norm_header,
    remap_hidden_columns,
    round_cent,
    rng_within_merge,
    split_medi_amount,
    split_totals,
)


def _blank_row(n):
    return [None] * n


def _oral_layout():
    """口腔医院 31 列三层表头(行3/4/5),扣款区简化为关键单元格"""
    r3, r4, r5 = _blank_row(31), _blank_row(31), _blank_row(31)
    for c, v in [(0, "序号"), (1, "姓名"), (2, "身份证"), (3, "部门"), (4, "岗位"),
                 (5, "职工号"), (6, "基本工资"), (7, "交通补贴"), (8, "应发工资"),
                 (9, "单位缴纳五险一金"), (10, "单位代理费"), (11, "转账合计"),
                 (12, "社保基数"), (13, "医保基数"), (14, "工伤基数"), (15, "公积金基数"),
                 (16, "扣      款      明     细"), (28, "个人所得税"), (29, "实发工资"),
                 (30, "实发合计")]:
        r3[c] = v
    for c, v in [(16, "养老"), (18, "失业"), (20, "医疗"), (22, "工伤险"),
                 (23, "公积金"), (25, "补缴及退款保险差额（个人）"),
                 (26, "单位代理费"), (27, "扣款合计")]:
        r4[c] = v
    for c, v in [(16, "单位"), (17, "个人"), (18, "单位"), (19, "个人"),
                 (20, "单位"), (21, "个人"), (22, "单位"), (23, "单位"), (24, "个人")]:
        r5[c] = v
    return [r3, r4, r5]


def _campus_a_layout():
    """吉林大学A 36 列三层表头,含公务员医疗补助(竖向合并 AB4:AB5)"""
    r3, r4, r5 = _blank_row(36), _blank_row(36), _blank_row(36)
    for c, v in [(0, "序号"), (1, "姓名"), (2, "身份证"), (4, "岗位"), (5, "职工号"),
                 (6, "基本工资"), (7, "补发工资"), (9, "应发工资"),
                 (10, "单位缴纳五险一金"), (11, "补缴及退款保险差额（单位）"),
                 (12, "单位代理费"), (13, "转账合计"), (14, "社保基数"),
                 (15, "医保基数"), (16, "工伤基数"), (17, "公积金基数"),
                 (18, "扣      款      明     细"), (33, "个人所得税"),
                 (34, "实发工资"), (35, "实发合计")]:
        r3[c] = v
    for c, v in [(18, "养老"), (20, "失业"), (22, "医疗"), (24, "工伤险"),
                 (25, "公积金"), (27, "公务员医疗补助"),
                 (28, "补缴及退款保险差额（单位）"),
                 (29, "补缴及退款保险差额（个人）"), (30, "单位代理费"), (31, "扣款合计")]:
        r4[c] = v
    for c, v in [(18, "单位"), (19, "个人"), (20, "单位"), (21, "个人"),
                 (22, "单位"), (23, "个人"), (24, "单位"), (25, "单位"), (26, "个人")]:
        r5[c] = v
    return [r3, r4, r5]


# ---------- 列定位 ----------

def test_find_oral_layout():
    base, unit, person = find_medi_columns(_oral_layout())
    assert (base, unit, person) == (14, 21, 22)  # N / U / V


def test_find_campus_a_layout():
    base, unit, person = find_medi_columns(_campus_a_layout())
    assert (base, unit, person) == (16, 23, 24)  # P / W / X


def test_campus_a_no_false_match_on_gongwuyuan():
    """公务员医疗补助(含“医疗”二字、竖向合并无单位/个人子格)不可误匹配"""
    rows = _campus_a_layout()
    # 诱惑:把公务员医疗补助放到医疗组前面,精确匹配+结构校验仍应选中真正的「医疗」
    _, unit, _ = find_medi_columns(rows)
    assert unit == 23


def test_missing_base_col_raises():
    rows = _oral_layout()
    rows[0][13] = "基数"  # 破坏医保基数表头
    with pytest.raises(ValueError):
        find_medi_columns(rows)


def test_missing_med_group_raises():
    rows = _oral_layout()
    rows[1][20] = None
    with pytest.raises(ValueError):
        find_medi_columns(rows)


def test_header_whitespace_normalized():
    rows = _oral_layout()
    rows[0][13] = " 医保基数 "
    rows[1][20] = "医　疗"  # 全角空格
    assert find_medi_columns(rows) == (14, 21, 22)


# ---------- 拆分计算 ----------

def test_split_sample_row():
    """真实样例:基数 10995,原值 846.62 → 长护 11.00,基本 835.62"""
    basic, care = split_medi_amount(846.62, 10995)
    assert care == Decimal("11.00")
    assert basic == Decimal("835.62")
    assert basic + care == Decimal("846.62")


def test_half_up_not_float_round():
    """10.995 必须 ROUND_HALF_UP 到 11.00(float round 会得 10.99)"""
    basic, care = split_medi_amount(100.00, 10995)
    assert care == Decimal("11.00")


def test_custom_rate():
    """长护比例可调:0.2% 时基数 10995 → 长护 21.99"""
    basic, care = split_medi_amount(846.62, 10995, rate=0.002)
    assert care == Decimal("21.99")
    assert basic == Decimal("824.63")


def test_base_missing_care_zero():
    basic, care = split_medi_amount(846.62, None)
    assert care == Decimal("0.00")
    assert basic == Decimal("846.62")


def test_negative_rate_clamped():
    """异常负基数时长护不小于 0"""
    basic, care = split_medi_amount(100.00, -5000)
    assert care == Decimal("0.00")
    assert basic == Decimal("100.00")


def test_zero_orig_zero_fill():
    """用户决策:原值为0 → 两列各记0.00,不按基数单独计长护(避免负基本)"""
    basic, care = split_medi_amount(0.0, 4393.2)
    assert (basic, care) == (Decimal("0.00"), Decimal("0.00"))


def test_plan_with_zero_orig_row():
    """深部探测实验室场景:一行原值0,一行正常拆分"""
    plan = build_split_plan([0.0, 846.62], [4393.2, 10995])
    assert plan == [
        (0, Decimal("0.00"), Decimal("0.00")),
        (1, Decimal("835.62"), Decimal("11.00")),
    ]


def test_is_number():
    assert is_number(846.62) and is_number(3) and is_number(" 12.5 ")
    assert not is_number(None) and not is_number("") and not is_number("合计")
    assert not is_number(True)  # bool 不算数值


def test_norm_header():
    assert norm_header(" 医保基数 ") == "医保基数"
    assert norm_header("医　疗") == "医疗"
    assert norm_header(None) == ""
    assert norm_header("补缴－退款") == "补缴-退款"


# ---------- 批量计划与合计 ----------

def test_build_plan_skips_blank_rows():
    """空白人员行(如口腔医院表盛秋来行:基数、医疗均空)跳过保持原样"""
    orig = [846.62, None, 500.00, "合计标记"]
    base = [10995, None, 8000, None]
    plan = build_split_plan(orig, base)
    assert [(i, b + c) for i, b, c in plan] == [(0, Decimal("846.62")), (2, Decimal("500.00"))]


def test_plan_default_rate_matches_doc_example():
    orig = [846.62] * 3
    base = [10995] * 3
    plan = build_split_plan(orig, base)
    assert len(plan) == 3
    assert all(c == Decimal("11.00") and b == Decimal("835.62") for _, b, c in plan)


def test_split_totals_with_orig_total():
    """真实合计口径:口腔医院表 U33=20791.6 → 基本+长护=20791.6"""
    plan = build_split_plan([846.62, 500.00], [10995, 8000])
    basic_total, care_total = split_totals(20791.6, plan)
    assert care_total == Decimal("19.00")  # 11.00(10995) + 8.00(8000)
    assert basic_total == Decimal("20772.60")
    assert basic_total + care_total == Decimal("20791.60")


def test_split_totals_without_orig_total():
    plan = build_split_plan([846.62], [10995])
    basic_total, care_total = split_totals(None, plan)
    assert (basic_total, care_total) == (Decimal("835.62"), Decimal("11.00"))


def test_default_rate_constant():
    assert LONG_CARE_RATE == Decimal("0.001")


# ---------- 隐藏列位移映射 ----------

def test_remap_hidden_no_shifts():
    """无删列无插列:位置不变"""
    assert remap_hidden_columns([4, 6], [], None) == {4: 4, 6: 6}


def test_remap_hidden_with_deletion():
    """隐藏列前方有列被删除:左移"""
    # 删除了第6列(职工号),原第8列 → 7
    assert remap_hidden_columns([4, 8], [6], None) == {4: 4, 8: 7}


def test_remap_hidden_with_insert():
    """隐藏列在插入点及之后:右移一格"""
    # 医保拆分在列18前插一列:原18、20 → 19、21
    assert remap_hidden_columns([4, 18, 20], [], 18) == {4: 4, 18: 19, 20: 21}


def test_remap_hidden_deleted_column_dropped():
    """被删除的隐藏列不再恢复(列已不存在)"""
    assert remap_hidden_columns([4, 6, 8], [4, 6], None) == {8: 6}


def test_remap_hidden_combined_shifts():
    """先删后插的组合(模拟真实流程):删职工号6,再在18插一列"""
    assert remap_hidden_columns([4, 8, 11, 20], [6], 17) == {4: 4, 8: 7, 11: 10, 20: 20}


# ---------- 公式转数值 ----------

def test_round_cent_half_up():
    """公式缓存值 10.995 → 11.00(float round 会得 10.99)"""
    assert round_cent(10.995) == Decimal("11.00")
    assert round_cent(10.994) == Decimal("10.99")


def test_round_cent_passthrough():
    """两位以内数值保持不变(补齐到分)"""
    assert round_cent(846.62) == Decimal("846.62")
    assert round_cent(66100.87) == Decimal("66100.87")
    assert round_cent("20791.6") == Decimal("20791.60")


def test_round_cent_non_numeric_none():
    """非数值(文本/空)不处理,调用方保留原公式"""
    assert round_cent(None) is None
    assert round_cent("") is None
    assert round_cent("文本") is None


# ---------- 单位名 / 年月提取 ----------

def test_extract_unit_name_same_cell():
    """口腔医院布局:B2='名称：...'"""
    assert extract_unit_name(["单位", "名称：吉林大学口腔医院", None]) == "吉林大学口腔医院"
    """吉林大学A布局:A2='单位名称：...'"""
    assert extract_unit_name(["单位名称：吉林大学A学院", None]) == "吉林大学A学院"


def test_extract_unit_name_adjacent_cell():
    """名称与值分格:「名称」一格,值在右邻格"""
    assert extract_unit_name(["名称", "吉林大学第二医院B（外联部）"]) == "吉林大学第二医院B（外联部）"


def test_extract_unit_name_missing_returns_none():
    """提取不到返回 None,由调用方回退原始文件名(绝不叫未知名称)"""
    assert extract_unit_name([None, 202607, ""]) is None
    assert extract_unit_name([]) is None


def test_extract_unit_name_plain_cell_fallback():
    """第二行无「名称」字样:在所有有值格里选最长文本,排除日期/纯数值/标签格"""
    assert extract_unit_name(["2026-07-14", "吉林大学第二医院B（外联部）"]) == "吉林大学第二医院B（外联部）"
    assert extract_unit_name(["填报时间：2026-07-14", "某某服务中心", 123]) == "某某服务中心"
    assert extract_unit_name([4393.2, "长春博众汽车零部件有限责任公司"]) == "长春博众汽车零部件有限责任公司"


def test_extract_unit_name_name_cell_beats_longer_plain_cell():
    """有「名称」格时优先,即使别的格更长"""
    assert extract_unit_name(["名称：XX小学", "这是一个很长很长的其他文字内容"]) == "XX小学"


def test_extract_year_month_row1_only():
    """口径:年月只在第一行所有有值格里找"""
    assert extract_year_month(["吉林大学第二医院B（外联部）2026年07月工资表"]) == "2026年07月"
    assert extract_year_month(["单位A2026年03月工资发放表", None, "备注"]) == "2026年03月"
    # 横杠日期无「年月」不匹配
    assert extract_year_month(["标题", "填报时间：2026-07-01"]) == ""


def test_extract_year_month_filename_fallback():
    """第一行没有年月时,从输入文件名兜底提取"""
    assert extract_year_month([None], "吉林大学第二医院B（外联部）2026年07月工资表.xlsx") == "2026年07月"
    assert extract_year_month([], "无日期的文件.xlsx") == ""


# ---------- rng_within_merge:子集再合并的守卫判定 ----------

def test_rng_within_merge_exact():
    """rng 恰为合并区本身:视为在区内,跳过 merge(空操作语义)"""
    assert rng_within_merge((1, 1, 1, 34), (1, 1, 1, 34)) is True


def test_rng_within_merge_subset():
    """真实案例:A2:G2 ⊂ 既有 A2:N2 合并区(单位名称),必须跳过 merge"""
    assert rng_within_merge((2, 1, 2, 7), (2, 1, 2, 14)) is True


def test_rng_within_merge_not_inside():
    """跨界/不相干/多区合并:不能跳过,维持原 merge 行为"""
    # rng 右界超出合并区(A2:AI2 跨 A2:N2 + U2:AI2 两区)
    assert rng_within_merge((2, 1, 2, 35), (2, 1, 2, 14)) is False
    # rng 完全在合并区外
    assert rng_within_merge((2, 15, 2, 20), (2, 1, 2, 14)) is False
    # 行超出
    assert rng_within_merge((1, 1, 3, 7), (2, 1, 2, 14)) is False


def test_rng_within_merge_none_bounds():
    """边界读取失败(COM 异常兜底)时不得跳过 merge"""
    assert rng_within_merge(None, (2, 1, 2, 14)) is False
    assert rng_within_merge((2, 1, 2, 7), None) is False
    assert rng_within_merge(None, None) is False


# ---------- compute_merged_anchor_restore:删列时跨列合并区锚点恢复 ----------

def test_merged_anchor_restore_plain_cell_not_restored():
    """真实案例:被删列「应纳税所得额」(35)合计行是普通单列格(-2578510.64),
    绝不恢复,避免覆盖右邻「个人所得税」(36)原本为 0 的合计值"""
    assert compute_merged_anchor_restore(190, 35, None, [4, 6, 8, 35]) is None


def test_merged_anchor_restore_vertical_only_merge_not_restored():
    """仅纵向合并(如 AI3:AI5「应纳税所得额」单列表头)随列彻底消失,不恢复"""
    assert compute_merged_anchor_restore(3, 35, (3, 35, 5, 35), [4, 6, 8, 35]) is None


def test_merged_anchor_restore_horizontal_merge_anchor_deleted_with_survivors():
    """真实案例:签名行 H193:O193(列 8~15)「部长、分管副总签字：」,
    列 4/6/8/35 被删后剩余列 9~15,新左上角为 9 - 3 = 6"""
    assert compute_merged_anchor_restore(193, 8, (193, 8, 193, 15), [4, 6, 8, 35]) == 6


def test_merged_anchor_restore_horizontal_merge_multiple_leading_cols_deleted():
    """合并区前两列(8, 9)均被删、列 10~15 存活:新左上角映射到原列 10 左移后的位置"""
    assert compute_merged_anchor_restore(193, 8, (193, 8, 193, 15), [4, 6, 8, 9, 35]) == 6


def test_merged_anchor_restore_horizontal_merge_all_cols_deleted():
    """合并区所有列(如养老 S4:T4 列 19~20)全被删:无存活列,不恢复(不覆盖右侧「失业」)"""
    assert compute_merged_anchor_restore(4, 19, (4, 19, 4, 20), [19, 20]) is None


def test_merged_anchor_restore_non_anchor_cell_skipped():
    """合并区非左上角单元格(如 C1:AL1 中间列)跳过,避免重复恢复或误覆盖"""
    assert compute_merged_anchor_restore(1, 4, (1, 3, 1, 38), [4, 6, 8]) is None
    assert compute_merged_anchor_restore(193, 9, (193, 8, 193, 15), [8, 9]) is None

