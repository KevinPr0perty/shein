import re
import html
from io import BytesIO
from copy import copy

import pandas as pd
import streamlit as st
from openpyxl import load_workbook


META_SHEETS = {
    "操作指引",
    "有效属性值",
    "有效品牌列表",
    "有效产地列表",
    "尺寸表模板",
}

COLOR_MAP = {
    "black": "黑色",
    "white": "白色",
    "red": "红色",
    "blue": "蓝色",
    "navy": "藏青色",
    "green": "绿色",
    "olive": "军绿色",
    "beige": "米色",
    "khaki": "卡其色",
    "brown": "棕色",
    "gray": "灰色",
    "grey": "灰色",
    "pink": "粉色",
    "purple": "紫色",
    "orange": "橙色",
    "yellow": "黄色",
    "gold": "金色",
    "silver": "银色",
    "burgundy": "酒红色",
    "maroon": "酒红色",
    "camel": "驼色",
    "apricot": "杏色",
    "coffee": "咖啡色",
    "multicolor": "多色",
    "multi": "多色",
    "transparent": "透明",
}

SIZE_MAP = {
    "2XL": "XXL",
    "3XL": "XXXL",
    "4XL": "XXXXL",
    "XXXL": "XXXL",
    "XXL": "XXL",
    "XL": "XL",
    "L": "L",
    "M": "M",
    "S": "S",
    "XS": "XS",
    "XXS": "XXS",
}


def clean_text(value: str) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value)
    text = re.sub(r"<br\s*/?>", "\n", text, flags=re.I)
    text = re.sub(r"</p>", "\n", text, flags=re.I)
    text = re.sub(r"<[^>]+>", " ", text)
    text = html.unescape(text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


@st.cache_data(show_spinner=False)
def read_shopify_csv(file_bytes: bytes) -> pd.DataFrame:
    return pd.read_csv(BytesIO(file_bytes))


@st.cache_data(show_spinner=False)
def parse_template(file_bytes: bytes):
    wb = load_workbook(BytesIO(file_bytes))
    target_sheets = [
        s for s in wb.sheetnames if s not in META_SHEETS and not s.startswith("MainAttr_") and not s.startswith("AttributeNames_")
    ]

    valid_options = {}
    if "有效属性值" in wb.sheetnames:
        ws = wb["有效属性值"]
        for row in ws.iter_rows(min_row=3, values_only=True):
            category = row[0]
            if not category:
                continue
            attr = row[2]
            values = [x for x in row[5:] if x not in (None, "")]
            valid_options.setdefault(category, {})[attr] = values

    origin_map = {}
    if "有效产地列表" in wb.sheetnames:
        ws = wb["有效产地列表"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] and row[1]:
                origin_map[str(row[0])] = str(row[1])

    result = {"sheets": {}, "target_sheets": target_sheets, "origin_map": origin_map, "workbook": wb}

    for sheet_name in target_sheets:
        ws = wb[sheet_name]
        headers_cn = [c.value for c in ws[2]]
        headers_en = [c.value for c in ws[3]]
        columns = []
        for idx, (cn, en) in enumerate(zip(headers_cn, headers_en), start=1):
            if cn is None:
                continue
            if idx == 10001:
                continue
            columns.append({"index": idx, "cn": cn, "en": en})

        base_category = re.sub(r"\(.*\)$", "", sheet_name).strip()
        suffix = re.search(r"\((\d+)-", sheet_name)
        cat_id = suffix.group(1) if suffix else None
        main_sheet = f"MainAttr_{cat_id}" if cat_id and f"MainAttr_{cat_id}" in wb.sheetnames else None
        attr_sheet = f"AttributeNames_{cat_id}" if cat_id and f"AttributeNames_{cat_id}" in wb.sheetnames else None

        main_attr_names = []
        secondary_attr_names = []
        if main_sheet:
            mws = wb[main_sheet]
            main_attr_names = [r[0] for r in mws.iter_rows(values_only=True) if r and r[0]]
        if attr_sheet:
            aws = wb[attr_sheet]
            secondary_attr_names = [r[0] for r in aws.iter_rows(values_only=True) if r and r[0]]

        result["sheets"][sheet_name] = {
            "columns": columns,
            "base_category": base_category,
            "valid_options": valid_options.get(base_category, {}),
            "main_attr_names": main_attr_names,
            "secondary_attr_names": secondary_attr_names,
        }
    return result



def keyword_blob(row: pd.Series, group: pd.DataFrame) -> str:
    values = [
        row.get("Title", ""),
        row.get("Handle", ""),
        row.get("Type", ""),
        row.get("Tags", ""),
        row.get("Body (HTML)", ""),
        group["Title"].dropna().astype(str).iloc[0] if group["Title"].dropna().shape[0] else "",
    ]
    return " ".join(map(str, values)).lower()



def infer_value(attr_name: str, text: str, valid_options: dict, defaults: dict) -> str:
    # User choice wins.
    if defaults.get(attr_name):
        return defaults[attr_name]

    def contains(*words):
        return any(w in text for w in words)

    if attr_name == "成分":
        if contains("polyester", "poly", "涤纶"):
            return "聚酯纤维(涤纶)"
        if contains("spandex", "elastane", "氨纶"):
            return "氨纶(拉架)"
        return "棉"

    if attr_name == "面料弹性":
        if contains("stretch", "elastic", "spandex", "elastane"):
            return "中弹"
        return "低弹"

    if attr_name == "合身类型":
        if contains("oversized", "loose", "宽松"):
            return "宽松"
        if contains("slim", "fitted", "skinny", "修身"):
            return "修身"
        if contains("compression", "tight", "紧身"):
            return "紧身"
        return "合体"

    if attr_name == "长度":
        if contains("cropped", "crop"):
            return "短"
        if contains("longline"):
            return "长款"
        return "常规款"

    if attr_name == "领型":
        if contains("hoodie", "hooded"):
            return "连帽"
        if contains("polo", "collar"):
            return "翻领"
        if contains("turtleneck", "mock neck"):
            return "高领"
        if contains("v-neck", "v neck"):
            return "小V领"
        return "小圆领"

    if attr_name == "季节":
        if contains("winter"):
            return "冬"
        if contains("summer"):
            return "夏"
        return "春/夏/秋"

    if attr_name == "袖长":
        if contains("sleeveless", "tank", "vest"):
            return "无袖"
        if contains("long sleeve", "long-sleeve"):
            return "长袖"
        if contains("3/4 sleeve", "three quarter"):
            return "七分袖"
        return "短袖"

    if attr_name == "袖型":
        return "常规袖/直筒袖"

    if attr_name == "类型":
        if contains("tank", "vest"):
            return "打底背心"
        if contains("long sleeve", "long-sleeve"):
            return "打底长袖"
        return "打底T恤"

    if attr_name == "门襟类型":
        if contains("henley", "half placket"):
            return "半开门襟"
        if contains("button", "button-down"):
            return "开门襟"
        return "套头衫"

    if attr_name == "年龄":
        return "全人群"

    if attr_name == "材质":
        if contains("denim"):
            return "牛仔布"
        if contains("linen"):
            return "亚麻"
        return "织物"

    if attr_name == "所在地":
        return "US"

    if attr_name == "用户（shein专选）":
        return "流行"

    if attr_name == "特征":
        return "透气(功能性)"

    if attr_name == "护理说明/注意事项":
        return "可机洗,不可干洗"

    if attr_name == "工艺选项":
        if contains("graphic", "print", "printed", "illustration", "art"):
            return "数码印花"
        return "胶印/水印"

    if attr_name == "场景":
        return "日常"

    if attr_name == "面料克重(gsm)":
        return "180gsm"

    return ""



def normalize_color(value: str, valid_values: list[str]) -> str:
    if not value:
        return ""
    raw = str(value).strip()
    if raw in valid_values:
        return raw
    lower = raw.lower()
    if lower in COLOR_MAP and COLOR_MAP[lower] in valid_values:
        return COLOR_MAP[lower]
    for english, chinese in COLOR_MAP.items():
        if english in lower and chinese in valid_values:
            return chinese
    return raw if raw in valid_values else ""



def normalize_size(value: str, valid_values: list[str]) -> str:
    if not value:
        return ""
    raw = str(value).strip().upper()
    mapped = SIZE_MAP.get(raw, raw)
    return mapped if mapped in valid_values else (raw if raw in valid_values else "")



def first_nonempty(series: pd.Series) -> str:
    for item in series:
        if pd.notna(item) and str(item).strip() != "":
            return str(item)
    return ""



def ordered_unique(values) -> list[str]:
    seen = set()
    out = []
    for v in values:
        if pd.isna(v) or str(v).strip() == "":
            continue
        s = str(v).strip()
        if s not in seen:
            seen.add(s)
            out.append(s)
    return out



def build_rows(shopify_df: pd.DataFrame, sheet_meta: dict, form_values: dict):
    valid_options = sheet_meta["valid_options"]
    main_attr_name = form_values.get("main_attribute") or (sheet_meta["main_attr_names"][0] if sheet_meta["main_attr_names"] else "颜色(27)")
    second_attr_name = form_values.get("secondary_attribute_1") or (sheet_meta["secondary_attr_names"][1] if len(sheet_meta["secondary_attr_names"]) > 1 else "尺寸(87)")
    third_attr_name = form_values.get("secondary_attribute_2") or form_values.get("optional_third_attr_name", "")

    main_valid = valid_options.get("颜色", [])
    size_valid = valid_options.get("尺寸", [])
    piece_valid = valid_options.get("件数", [])

    df = shopify_df.copy()
    for col in ["Handle", "Variant SKU", "Title", "Body (HTML)", "Type", "Tags", "Image Src", "Variant Image", "Option1 Name", "Option1 Value", "Option2 Name", "Option2 Value"]:
        if col not in df.columns:
            df[col] = ""

    product_rows = df[df["Handle"].notna() & df["Variant SKU"].notna() & (df["Variant SKU"].astype(str).str.strip() != "")].copy()
    grouped = df.groupby("Handle", dropna=True)

    results = []
    for _, row in product_rows.iterrows():
        handle = str(row.get("Handle", "")).strip()
        group = grouped.get_group(handle)
        text = keyword_blob(row, group)

        title = first_nonempty(group["Title"])
        description = clean_text(first_nonempty(group["Body (HTML)"]))
        images = ordered_unique(list(group["Image Src"]) + list(group["Variant Image"]))
        variant_image = str(row.get("Variant Image", "") or "").strip()
        if variant_image:
            main_img = variant_image
        else:
            main_img = images[0] if images else ""
        square_img = main_img if form_values.get("copy_main_to_square") else ""
        piece_img = ""

        detail_imgs = images[: form_values.get("detail_image_count", 2)]
        while len(detail_imgs) < form_values.get("detail_image_count", 2):
            detail_imgs.append(main_img)

        option1_name = str(row.get("Option1 Name", "") or "").lower()
        option2_name = str(row.get("Option2 Name", "") or "").lower()
        option1_value = row.get("Option1 Value", "")
        option2_value = row.get("Option2 Value", "")

        color_value = ""
        size_value = ""
        if "color" in option1_name or "colour" in option1_name:
            color_value = option1_value
        elif "size" in option1_name:
            size_value = option1_value
        if "color" in option2_name or "colour" in option2_name:
            color_value = option2_value
        elif "size" in option2_name:
            size_value = option2_value
        if not color_value:
            color_value = option1_value
        if not size_value:
            size_value = option2_value

        color_cn = normalize_color(color_value, main_valid)
        size_cn = normalize_size(size_value, size_valid)
        pieces = form_values.get("set_count", "")
        if pieces and pieces not in piece_valid:
            pieces = ""

        weight_unit = form_values.get("weight_unit", "g")
        grams = row.get("Variant Grams")
        if pd.notna(grams) and str(grams).strip() != "":
            if weight_unit == "g":
                weight = int(float(grams))
            else:
                weight = round(float(grams) / 453.59237, 3)
        else:
            weight = form_values.get("default_weight") or ""

        stock_value = row.get("Variant Inventory Qty")
        if pd.isna(stock_value) or str(stock_value).strip() == "":
            stock_value = form_values.get("default_stock")

        shein_row = {
            "supplier_code": handle,
            "supplier_sku": str(row.get("Variant SKU", "") or "").strip(),
            "default_product_name[en]": title,
            "multi_product_name[es]": "",
            "default_product_desc[en]": description,
            "multi_product_desc[es]": "",
            "brand_code": form_values.get("brand_code", ""),
            "origin_code": form_values.get("origin_code", ""),
            "ip_character": form_values.get("ip_character", ""),
            "main_img": main_img,
            "square_img": square_img,
            "piece_img": piece_img,
            "stock[美国+PS3345241766]": stock_value,
            "weight": weight,
            "weight_unit": weight_unit,
            "length": form_values.get("package_length", ""),
            "width": form_values.get("package_width", ""),
            "height": form_values.get("package_height", ""),
            "length_width_height_unit": form_values.get("dimension_unit", "cm"),
            "package_type": form_values.get("package_type", ""),
            "sale_price": row.get("Variant Price", ""),
            "sale_type": form_values.get("sale_type", ""),
            "expected_sale_date": form_values.get("expected_sale_date", ""),
            "ref_product_link": "",
            "cost_price_links": "",
            "sizeChart_template_name": form_values.get("size_chart_template_name", ""),
            "main_attribute": main_attr_name,
            "main_attribute_value": color_cn,
            "secondary_attribute_1": second_attr_name,
            "secondary_attribute_1_value": size_cn,
            "secondary_attribute_2": third_attr_name,
            "secondary_attribute_2_value": pieces if third_attr_name else "",
        }

        for i in range(1, 11):
            shein_row[f"detail_img_{i}"] = detail_imgs[i - 1] if i <= len(detail_imgs) else ""
        shein_row["sku_img"] = variant_image or main_img

        # Auto-fill attributes using exact template column names.
        for attr_name in valid_options:
            shein_row[get_header_key(attr_name, sheet_meta["columns"])] = infer_value(attr_name, text, valid_options, form_values)

        results.append(shein_row)

    return pd.DataFrame(results)



def get_header_key(attr_base_name: str, columns: list[dict]) -> str:
    for col in columns:
        cn = str(col["cn"])
        if cn == attr_base_name or cn.startswith(attr_base_name + "("):
            return col["en"]
    return attr_base_name



def apply_to_workbook(template_bytes: bytes, sheet_name: str, output_df: pd.DataFrame) -> bytes:
    wb = load_workbook(BytesIO(template_bytes))
    ws = wb[sheet_name]
    headers_en = [c.value for c in ws[3]]

    # Clear existing data rows.
    if ws.max_row >= 7:
        for row in ws.iter_rows(min_row=7, max_row=ws.max_row):
            for cell in row:
                cell.value = None

    # Write rows.
    for r_idx, (_, row) in enumerate(output_df.iterrows(), start=7):
        for c_idx, header in enumerate(headers_en, start=1):
            if not header:
                continue
            if header in row.index:
                ws.cell(r_idx, c_idx).value = row[header]

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio.getvalue()


st.set_page_config(page_title="Shopify → SHEIN 模板转换", layout="wide")
st.title("Shopify → SHEIN 模板转换器")
st.caption("上传 Shopify 产品导出 CSV 和 SHEIN 批量模板，自动生成可上传的 SHEIN Excel。")

with st.sidebar:
    st.header("1) 上传文件")
    shopify_file = st.file_uploader("Shopify CSV", type=["csv"])
    template_file = st.file_uploader("SHEIN 模板", type=["xlsx"])

if not shopify_file or not template_file:
    st.info("先上传两个文件。")
    st.stop()

shopify_bytes = shopify_file.getvalue()
template_bytes = template_file.getvalue()
shopify_df = read_shopify_csv(shopify_bytes)
template_meta = parse_template(template_bytes)

with st.sidebar:
    st.header("2) 选择模板页")
    sheet_name = st.selectbox("SHEIN 分类页", template_meta["target_sheets"])

sheet_meta = template_meta["sheets"][sheet_name]
valid_options = sheet_meta["valid_options"]
origin_map = template_meta["origin_map"]

with st.sidebar:
    st.header("3) 基础设置")
    origin_display = st.selectbox("产地", [""] + list(origin_map.keys()), index=0)
    origin_code = origin_map.get(origin_display, "")
    brand_code = st.text_input("品牌代码（可留空）", "")
    ip_character = st.text_input("商品 IP（可留空）", "")
    default_stock = st.number_input("默认库存", min_value=0, value=999)
    default_weight = st.number_input("默认重量", min_value=0.0, value=0.0, step=1.0)
    weight_unit = st.selectbox("重量单位", ["g", "lb"])
    size_chart_template_name = st.text_input("尺寸表模板名称（可留空）", "")
    copy_main_to_square = st.checkbox("首图同步到方块图", value=True)
    detail_image_count = st.slider("自动填充细节图数量", min_value=2, max_value=10, value=2)
    package_type = st.text_input("包装类型（可留空）", "")
    package_length = st.text_input("长（可留空）", "")
    package_width = st.text_input("宽（可留空）", "")
    package_height = st.text_input("高（可留空）", "")
    dimension_unit = st.selectbox("长宽高单位", ["cm", "Inch", "Ft"])
    sale_type = st.selectbox("上架方式", ["", "自动上架(1)", "定时上架(2)"])
    expected_sale_date = st.text_input("首次期望上架日期（定时上架时填）", "")

st.subheader("4) 自动属性规则")
col1, col2, col3 = st.columns(3)
with col1:
    main_attribute = st.selectbox("规格1（主规格）", sheet_meta["main_attr_names"] or ["颜色(27)"])
    secondary_attribute_1 = st.selectbox("规格2", sheet_meta["secondary_attr_names"] or ["尺寸(87)"])
    third_options = [""] + (sheet_meta["secondary_attr_names"] or [])
    secondary_attribute_2 = st.selectbox("规格3（可选）", third_options, index=third_options.index("件数(1001211)") if "件数(1001211)" in third_options else 0)
    set_count = ""
    if secondary_attribute_2 == "件数(1001211)":
        set_count = st.selectbox("件数值", [""] + valid_options.get("件数", []))

with col2:
    material_default = st.selectbox("成分默认值", valid_options.get("成分", ["棉"]) or ["棉"], index=(valid_options.get("成分", ["棉"]) or ["棉"]).index("棉") if "棉" in (valid_options.get("成分", ["棉"]) or ["棉"]) else 0)
    fit_default = st.selectbox("合身类型默认值", valid_options.get("合身类型", ["合体"]) or ["合体"], index=(valid_options.get("合身类型", ["合体"]) or ["合体"]).index("合体") if "合体" in (valid_options.get("合身类型", ["合体"]) or ["合体"]) else 0)
    neck_default = st.selectbox("领型默认值", valid_options.get("领型", ["小圆领"]) or ["小圆领"], index=(valid_options.get("领型", ["小圆领"]) or ["小圆领"]).index("小圆领") if "小圆领" in (valid_options.get("领型", ["小圆领"]) or ["小圆领"]) else 0)
    sleeve_default = st.selectbox("袖长默认值", valid_options.get("袖长", ["短袖"]) or ["短袖"], index=(valid_options.get("袖长", ["短袖"]) or ["短袖"]).index("短袖") if "短袖" in (valid_options.get("袖长", ["短袖"]) or ["短袖"]) else 0)

with col3:
    tech_default = st.selectbox("工艺选项默认值", [""] + valid_options.get("工艺选项", []))
    scene_default = st.selectbox("场景默认值", [""] + valid_options.get("场景", []), index=([""] + valid_options.get("场景", [])).index("日常") if "日常" in ([""] + valid_options.get("场景", [])) else 0)
    feature_default = st.selectbox("特征默认值", [""] + valid_options.get("特征", []), index=([""] + valid_options.get("特征", [])).index("透气(功能性)") if "透气(功能性)" in ([""] + valid_options.get("特征", [])) else 0)
    care_default = st.selectbox("护理说明默认值", [""] + valid_options.get("护理说明/注意事项", []), index=([""] + valid_options.get("护理说明/注意事项", [])).index("可机洗,不可干洗") if "可机洗,不可干洗" in ([""] + valid_options.get("护理说明/注意事项", [])) else 0)

form_values = {
    "origin_code": origin_code,
    "brand_code": brand_code,
    "ip_character": ip_character,
    "default_stock": default_stock,
    "default_weight": default_weight,
    "weight_unit": weight_unit,
    "size_chart_template_name": size_chart_template_name,
    "copy_main_to_square": copy_main_to_square,
    "detail_image_count": detail_image_count,
    "package_type": package_type,
    "package_length": package_length,
    "package_width": package_width,
    "package_height": package_height,
    "dimension_unit": dimension_unit,
    "sale_type": sale_type,
    "expected_sale_date": expected_sale_date,
    "main_attribute": main_attribute,
    "secondary_attribute_1": secondary_attribute_1,
    "secondary_attribute_2": secondary_attribute_2,
    "set_count": set_count,
    "成分": material_default,
    "合身类型": fit_default,
    "领型": neck_default,
    "袖长": sleeve_default,
    "工艺选项": tech_default,
    "场景": scene_default,
    "特征": feature_default,
    "护理说明/注意事项": care_default,
}

preview_df = build_rows(shopify_df, sheet_meta, form_values)

st.subheader("结果预览")
st.write(f"生成 SKU 行数: **{len(preview_df)}**")
missing_cols = []
for must in ["supplier_code", "supplier_sku", "default_product_name[en]", "main_attribute_value", "secondary_attribute_1_value"]:
    if must in preview_df.columns and preview_df[must].astype(str).str.strip().eq("").any():
        missing_cols.append(must)
if missing_cols:
    st.warning(f"这些字段仍有空值，上传前建议检查：{', '.join(missing_cols)}")

st.dataframe(preview_df.head(50), use_container_width=True)

output_bytes = apply_to_workbook(template_bytes, sheet_name, preview_df)
st.download_button(
    "下载 SHEIN Excel",
    data=output_bytes,
    file_name="shein_filled_template.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True,
)
