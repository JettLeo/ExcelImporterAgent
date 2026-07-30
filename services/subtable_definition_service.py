from copy import deepcopy
from typing import Any, Dict


SUBTABLE_DEFINITION_FIELDS = {
    "selfID", "joinID", "checkList", "ownCheckList", "checkName", "checkName1", "checkName2",
    "checkMM", "curCheckMM", "design", "curDesign", "detail", "checkMethod", "checkValue",
    "checkValues", "orgCheckValue", "unit", "ruleId", "decimalNum", "layerType", "valueType",
    "needDesign", "needAllow", "isStress", "typeID", "designIdx", "aSelfId", "statSubID",
    "sign", "sortList", "detailListResult"
}


def restore_subtable_definition_fields(
    rows: list[Dict[str, Any]],
    sub_template: list[Dict[str, Any]],
    subtable_template_key,
    normalize_check_list_value,
    is_check_name_field,
    first_non_empty,
    should_assign_cur_design,
    value_type_of,
) -> list[Dict[str, Any]]:
    template_by_key: Dict[tuple[str, ...], Dict[str, Any]] = {}
    template_by_check_list: Dict[str, Dict[str, Any]] = {}
    for template_row in sub_template:
        if not isinstance(template_row, dict):
            continue
        key = subtable_template_key(template_row)
        if key and key not in template_by_key:
            template_by_key[key] = template_row
        check_list = normalize_check_list_value(template_row.get("checkList"))
        if check_list and check_list not in template_by_check_list:
            template_by_check_list[check_list] = template_row

    restored: list[Dict[str, Any]] = []
    for row in rows:
        row = deepcopy(row)
        measured_detail_list = deepcopy(row.get("detailList")) if "detailList" in row else []
        measured_detail_label_list = deepcopy(row.get("detailLabelList")) if "detailLabelList" in row else []
        measured_detail_id_list = deepcopy(row.get("detailIdList")) if "detailIdList" in row else None
        measured_cur_design = row.get("curDesign")
        template_row = template_by_key.get(subtable_template_key(row))
        if template_row is None:
            template_row = template_by_check_list.get(normalize_check_list_value(row.get("checkList")))
        if template_row:
            template_fields = set(SUBTABLE_DEFINITION_FIELDS)
            template_fields.update(field for field in template_row.keys() if is_check_name_field(str(field)))
            for field in template_fields:
                if field in template_row:
                    row[field] = deepcopy(template_row.get(field))

        row["curCheckMM"] = first_non_empty(row.get("curCheckMM"), row.get("checkMM"))
        if not should_assign_cur_design(row):
            if "curDesign" in row:
                row["curDesign"] = None
        elif measured_cur_design not in (None, ""):
            row["curDesign"] = measured_cur_design
        row.pop("checkListDetailList", None)
        row["detailList"] = measured_detail_list if isinstance(measured_detail_list, list) else []
        row["detailLabelList"] = measured_detail_label_list if isinstance(measured_detail_label_list, list) else []
        if measured_detail_id_list is not None and value_type_of(row) > 0:
            row["detailIdList"] = measured_detail_id_list
        else:
            if isinstance(row.get("detailIdList"), list) and all(item in (None, "") for item in row["detailIdList"]):
                row.pop("detailIdList", None)
        row["detailListResult"] = []
        restored.append(row)
    return restored
