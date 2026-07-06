# -*- coding: utf-8 -*-
"""会员运营指标 sheet 中线下/线上/全渠道行的动态识别工具。"""

SECTION_LABELS = ("线下", "线上", "全渠道")


def _normalize_label(value):
    if value is None:
        return ""
    return str(value).strip().replace(" ", "")


def _match_section_label(value):
    text = _normalize_label(value)
    for label in SECTION_LABELS:
        if text == _normalize_label(label):
            return label
    return None


def find_member_ops_section_rows(get_cell_value, max_row=60):
    """
    扫描 D 列，定位线下/线上/全渠道所在行。
    返回 offline_row、online_row、omni_row 及对比行范围。
    """
    found = {}
    for row in range(1, max_row + 1):
        label = _match_section_label(get_cell_value(row))
        if label and label not in found:
            found[label] = row

    missing = [label for label in SECTION_LABELS if label not in found]
    if missing:
        raise ValueError(f"D列未找到标签：{', '.join(missing)}")

    offline_row = found["线下"]
    online_row = found["线上"]
    omni_row = found["全渠道"]
    if not (offline_row < online_row < omni_row):
        raise ValueError(
            "D列标签行顺序异常："
            f"线下={offline_row}, 线上={online_row}, 全渠道={omni_row}"
        )

    return {
        "offline_row": offline_row,
        "online_row": online_row,
        "omni_row": omni_row,
        "offline_compare_rows": range(3, offline_row),
        "online_compare_rows": range(offline_row + 1, online_row),
    }


def find_member_ops_section_rows_openpyxl(worksheet, max_row=60):
    return find_member_ops_section_rows(
        lambda row: worksheet[f"D{row}"].value,
        max_row=max_row,
    )


def find_member_ops_section_rows_xlwings(sht, max_row=60):
    return find_member_ops_section_rows(
        lambda row: sht.range(f"D{row}").value,
        max_row=max_row,
    )
