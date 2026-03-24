import html
import re
from io import BytesIO
from typing import Dict, List, Tuple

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
    "apricot": "杏色",
    "coffee": "咖啡色",
    "multicolor": "多色",
    "multi": "多色",
}

SIZE_MAP = {
    "2XS": "XXS",
    "XXS": "XXS",
    "XS": "XS",
    "S": "S",
    "M": "M",
    "L": "L",
    "XL": "XL",
    "2XL": "XXL",
    "XXL": "XXL",
    "3XL": "XXXL",
    "XXXL": "XXXL",
    "4XL": "XXXXL",
    "XXXXL": "XXXXL",
    "5XL": "XXXXXL",
}

PROFILE_DEFAULTS = {
    "基础短袖T恤": {
        "领型": "小圆领",
        "袖长": "短袖",
        "类型": "打底T恤",
        "长度": "常规款",
        "合身类型": "合体",
        "门襟类型": "套头衫",
        "工艺选项": "",
        "场景": "日常",
    },
    "酸洗/做旧T恤": {
        "领型": "小圆领",
        "袖长": "短袖",
        "类型": "打底T恤",
        "长度": "常规款",
        "合身类型": "合体",
        "门襟类型": "套头衫",
        "工艺选项": "水洗",
        "场景": "日常",
    },
    "印花/图案T恤": {
        "领型": "小圆领",
        "袖长": "短袖",
        "类型": "打底T恤",
        "长度": "常规款",
        "合身类型": "合体",
        "门襟类型": "套头衫",
        "工艺选项": "数码印花",
        "场景": "日常",
    },
    "长袖打底": {
        "领型": "小圆领",
        "袖长": "长袖",
        "类型": "打底长袖",
        "长度": "常规款",
        "合身类型": "合体",
        "门襟类型": "套头衫",
        "工艺选项": "",
        "场景": "日常",
    },
    "背心/无袖": {
        "领型": "小圆领",
        "袖长": "无袖",
        "类型": "打底背心",
        "长度": "常规款",
        "合身类型": "合体",
        "门襟类型": "套头衫",
        "工艺选项": "",
        "场景": "日常",
    },
}


def clean_text(value: str) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value)
    text = re.sub(r"<br\s*/?>", "\n", text, flags=re.I)
    text = re.sub(r"</p>", "\n", text, flags=re.I)
    text = re.sub(r"<img[^>]*>", " ", text, flags=re.I)
    text = re.sub(r"<[^>]+>", " ", text)
    text = html.unescape(text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def normalize_title(value: str) -> str:
    text = clean_text(value)
    text = re.sub(r"\s*[-–—]+\s*", " - ", text)
    text = re.sub(r"\s+", " ", text).strip(" -")
    return text[:1000]


def plain_description(html_text: str, max_len: int = 5000) -> str:
    text = clean_text(html_text)
    if not text:
        return ""
    parts = re.split(r"(?<=[.!?])\s+", text)
    parts = [p.strip() for p in parts if p.strip()]
    short = " ".join(parts[:5]) if parts else text
    return short[:max_len]


def first_nonempty(series: pd.Series) -> str:
    for item in series:
        if pd.notna(item) and str(item).strip() != "":
            return str(item).strip()
    return ""


def ordered_unique(values) -> List[str]:
    seen = set()
    out = []
    for value in values:
        if pd.isna(value) or str(value).strip() == "":
            continue
        value = str(value).strip()
        if value not in seen:
            seen.add(value)
            out.append(value)
    return out


@st.cache_data(show_spinner=False)
def read_shopify_csv(file_bytes: bytes) -> pd.DataFrame:
    return pd.read_csv(BytesIO(file_bytes))


@st.cache_data(show_spinner=False)
def parse_template(file_bytes: bytes):
    wb = load_workbook(BytesIO(file_bytes))
    target_sheets = [
        s
        for s in wb.sheetnames
        if s not in META_SHEETS and not s.startswith("MainAttr_") and not s.startswith("AttributeNames_") and s != "导入结果"
    ]

    valid_options: Dict[str, Dict[str, List[str]]] = {}
    if "有效属性值" in wb.sheetnames:
        ws = wb["有效属性值"]
        for row in ws.iter_rows(min_row=3, values_only=True):
            category = row[0]
            if not category:
                continue
            attr_name = row[2]
            values = [str(x).strip() for x in row[5:] if x not in (None, "")]
            valid_options.setdefault(str(category).strip(), {})[str(attr_name).strip()] = values

    origin_map = {}
    if "有效产地列表" in wb.sheetnames:
        ws = wb["有效产地列表"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] and row[1]:
                origin_map[str(row[0]).strip()] = str(row[1]).strip()

    out = {"target_sheets": target_sheets, "sheets": {}, "origin_map": origin_map}
    for sheet_name in target_sheets:
        ws = wb[sheet_name]
        columns = []
        for idx in range(1, ws.max_column + 1):
            cn = ws.cell(2, idx).value
            en = ws.cell(3, idx).value
            if cn is None:
                continue
            columns.append({"index": idx, "cn": str(cn).strip(), "en": str(en).strip() if en else "", "required": ws.cell(4, idx).value})

        base_category = re.sub(r"\(.*\)$", "", sheet_name).strip()
        suffix = re.search(r"\((\d+)-", sheet_name)
        cat_id = suffix.group(1) if suffix else None
        main_attr_sheet = f"MainAttr_{cat_id}" if cat_id and f"MainAttr_{cat_id}" in wb.sheetnames else None
        secondary_attr_sheet = f"AttributeNames_{cat_id}" if cat_id and f"AttributeNames_{cat_id}" in wb.sheetnames else None
        main_attrs = []
        secondary_attrs = []
        if main_attr_sheet:
            main_attrs = [str(r[0]).strip() for r in wb[main_attr_sheet].iter_rows(values_only=True) if r and r[0]]
        if secondary_attr_sheet:
            secondary_attrs = [str(r[0]).strip() for r in wb[secondary_attr_sheet].iter_rows(values_only=True) if r and r[0]]

        out["sheets"][sheet_name] = {
            "columns": columns,
            "base_category": base_category,
            "valid_options": valid_options.get(base_category, {}),
            "main_attrs": main_attrs,
            "secondary_attrs": secondary_attrs,
        }
    return out


def build_column_maps(columns: List[dict]) -> Tuple[Dict[str, str], Dict[str, str]]:
    en_to_cn = {}
    base_to_en = {}
    for col in columns:
        cn = col["cn"]
        en = col["en"]
        if en:
            en_to_cn[en] = cn
        base_cn = re.sub(r"\(.*\)$", "", cn).strip()
        if base_cn and en and base_cn not in base_to_en:
            base_to_en[base_cn] = en
    return en_to_cn, base_to_en


def normalize_color(value: str, valid_values: List[str]) -> str:
    if not value:
        return ""
    raw = str(value).strip()
    if raw in valid_values:
        return raw
    lower = raw.lower()
    if lower in COLOR_MAP and COLOR_MAP[lower] in valid_values:
        return COLOR_MAP[lower]
    for eng, zh in COLOR_MAP.items():
        if eng in lower and zh in valid_values:
            return zh
    return raw if raw in valid_values else ""


def normalize_size(value: str, valid_values: List[str]) -> str:
    if not value:
        return ""
    raw = str(value).strip().upper()
    mapped = SIZE_MAP.get(raw, raw)
    if mapped in valid_values:
        return mapped
    return raw if raw in valid_values else ""


def infer_profile(text: str) -> str:
    if any(k in text for k in ["tank", "vest", "sleeveless", "无袖"]):
        return "背心/无袖"
    if any(k in text for k in ["long sleeve", "long-sleeve", "长袖"]):
        return "长袖打底"
    if any(k in text for k in ["acid wash", "washed", "vintage wash", "做旧", "酸洗", "水洗"]):
        return "酸洗/做旧T恤"
    if any(k in text for k in ["graphic", "print", "printed", "illustration", "logo", "图案", "印花"]):
        return "印花/图案T恤"
    return "基础短袖T恤"


def choose_allowed(candidate: str, valid_values: List[str], fallback: str = "") -> str:
    if candidate and candidate in valid_values:
        return candidate
    if fallback and fallback in valid_values:
        return fallback
    return ""


def infer_attribute(attr_name: str, text: str, valid_values: List[str], profile_defaults: Dict[str, str], user_defaults: Dict[str, str]) -> str:
    if user_defaults.get(attr_name):
        return choose_allowed(user_defaults[attr_name], valid_values, user_defaults[attr_name])
    if profile_defaults.get(attr_name):
        prof = choose_allowed(profile_defaults[attr_name], valid_values, profile_defaults[attr_name])
        if prof:
            return prof

    def has(*words):
        return any(w in text for w in words)

    if attr_name == "成分":
        if has("polyester", "涤纶"):
            return choose_allowed("聚酯纤维(涤纶)", valid_values, "棉")
        if has("spandex", "elastane", "氨纶"):
            return choose_allowed("氨纶(拉架)", valid_values, "棉")
        return choose_allowed("棉", valid_values, "")
    if attr_name == "面料弹性":
        return choose_allowed("中弹" if has("stretch", "elastic", "spandex", "elastane") else "低弹", valid_values, "低弹")
    if attr_name == "合身类型":
        if has("oversized", "loose", "宽松"):
            return choose_allowed("宽松", valid_values, "合体")
        if has("slim", "fitted", "修身"):
            return choose_allowed("修身", valid_values, "合体")
        if has("tight", "compression", "紧身"):
            return choose_allowed("紧身", valid_values, "合体")
        return choose_allowed("合体", valid_values, "")
    if attr_name == "长度":
        if has("cropped", "crop"):
            return choose_allowed("短", valid_values, "常规款")
        if has("longline"):
            return choose_allowed("长款", valid_values, "常规款")
        return choose_allowed("常规款", valid_values, "")
    if attr_name == "领型":
        if has("hoodie", "hooded"):
            return choose_allowed("连帽", valid_values, "小圆领")
        if has("v-neck", "v neck"):
            return choose_allowed("小V领", valid_values, "小圆领")
        if has("turtleneck", "mock neck"):
            return choose_allowed("高领", valid_values, "小圆领")
        return choose_allowed("小圆领", valid_values, "")
    if attr_name == "季节":
        if has("winter"):
            return choose_allowed("冬", valid_values, "春/夏/秋")
        if has("summer"):
            return choose_allowed("夏", valid_values, "春/夏/秋")
        return choose_allowed("春/夏/秋", valid_values, "")
    if attr_name == "袖长":
        if has("tank", "vest", "sleeveless", "无袖"):
            return choose_allowed("无袖", valid_values, "短袖")
        if has("long sleeve", "long-sleeve", "长袖"):
            return choose_allowed("长袖", valid_values, "短袖")
        return choose_allowed("短袖", valid_values, "")
    if attr_name == "袖型":
        return choose_allowed("常规袖/直筒袖", valid_values, "")
    if attr_name == "类型":
        if has("tank", "vest", "sleeveless", "无袖"):
            return choose_allowed("打底背心", valid_values, "打底T恤")
        if has("long sleeve", "long-sleeve", "长袖"):
            return choose_allowed("打底长袖", valid_values, "打底T恤")
        return choose_allowed("打底T恤", valid_values, "")
    if attr_name == "门襟类型":
        if has("button", "henley"):
            return choose_allowed("半开门襟", valid_values, "套头衫")
        return choose_allowed("套头衫", valid_values, "")
    if attr_name == "年龄":
        return choose_allowed("全人群", valid_values, "")
    if attr_name == "材质":
        if has("denim"):
            return choose_allowed("牛仔布", valid_values, "织物")
        if has("linen"):
            return choose_allowed("亚麻", valid_values, "织物")
        return choose_allowed("织物", valid_values, "")
    if attr_name == "所在地":
        return choose_allowed("US", valid_values, "")
    if attr_name == "用户（shein专选）":
        return choose_allowed("流行", valid_values, "")
    if attr_name == "特征":
        if has("breathable", "透气"):
            return choose_allowed("透气(功能性)", valid_values, "")
        return choose_allowed("舒适", valid_values, "")
    if attr_name == "护理说明/注意事项":
        return choose_allowed("可机洗,不可干洗", valid_values, "")
    if attr_name == "套装数":
        return choose_allowed("1PC", valid_values, "")
    if attr_name == "工艺选项":
        if has("acid wash", "washed", "水洗", "酸洗", "做旧"):
            return choose_allowed("水洗", valid_values, "")
        if has("graphic", "print", "printed", "illustration", "图案", "印花"):
            return choose_allowed("数码印花", valid_values, "")
        return ""
    if attr_name == "次要材质":
        return choose_allowed("棉", valid_values, "")
    if attr_name == "场景":
        return choose_allowed("日常", valid_values, "")
    if attr_name == "节日":
        return ""
    if attr_name == "面料克重(gsm)":
        return choose_allowed("180gsm", valid_values, "")
    if attr_name == "主料类型":
        return choose_allowed("针织面料", valid_values, "")
    if attr_name == "主料类型2":
        return choose_allowed("针织面料", valid_values, "")
    return ""


def make_keyword_blob(row: pd.Series, group: pd.DataFrame) -> str:
    values = [
        row.get("Title", ""),
        row.get("Handle", ""),
        row.get("Type", ""),
        row.get("Tags", ""),
        row.get("Body (HTML)", ""),
        first_nonempty(group["Title"]) if "Title" in group else "",
    ]
    return " ".join(str(v) for v in values if pd.notna(v)).lower()


def get_variant_option_values(row: pd.Series) -> Tuple[str, str]:
    option1_name = str(row.get("Option1 Name", "") or "").lower()
    option2_name = str(row.get("Option2 Name", "") or "").lower()
    option1_value = row.get("Option1 Value", "")
    option2_value = row.get("Option2 Value", "")

    color_value = ""
    size_value = ""
    if "color" in option1_name or "colour" in option1_name:
        color_value = option1_value
    if "size" in option1_name:
        size_value = option1_value
    if "color" in option2_name or "colour" in option2_name:
        color_value = option2_value
    if "size" in option2_name:
        size_value = option2_value
    if not color_value:
        color_value = option1_value
    if not size_value:
        size_value = option2_value
    return str(color_value or "").strip(), str(size_value or "").strip()


def build_output_rows(shopify_df: pd.DataFrame, sheet_meta: dict, form_values: dict) -> Tuple[pd.DataFrame, pd.DataFrame]:
    columns = sheet_meta["columns"]
    _, base_to_en = build_column_maps(columns)
    valid_options = sheet_meta["valid_options"]
    main_valid = valid_options.get("颜色", [])
    size_valid = valid_options.get("尺寸", [])
    count_valid = valid_options.get("件数", [])

    df = shopify_df.copy()
    needed_cols = [
        "Handle", "Variant SKU", "Title", "Body (HTML)", "Type", "Tags", "Image Src", "Variant Image",
        "Option1 Name", "Option1 Value", "Option2 Name", "Option2 Value", "Variant Grams", "Variant Price", "Variant Inventory Qty"
    ]
    for col in needed_cols:
        if col not in df.columns:
            df[col] = ""

    product_rows = df[df["Handle"].notna() & df["Variant SKU"].notna() & (df["Variant SKU"].astype(str).str.strip() != "")].copy()
    grouped = df.groupby("Handle", dropna=True)

    output_rows = []
    report_rows = []

    for _, row in product_rows.iterrows():
        handle = str(row.get("Handle", "") or "").strip()
        group = grouped.get_group(handle)
        title = normalize_title(first_nonempty(group["Title"]))
        description = plain_description(first_nonempty(group["Body (HTML)"]))
        all_images = ordered_unique(list(group["Image Src"]) + list(group["Variant Image"]))
        variant_image = str(row.get("Variant Image", "") or "").strip()
        main_img = variant_image or (all_images[0] if all_images else "")
        square_img = main_img if form_values["copy_main_to_square"] else ""
        detail_count = int(form_values["detail_image_count"])
        detail_imgs = all_images[:detail_count]
        while len(detail_imgs) < detail_count:
            detail_imgs.append(main_img)

        color_raw, size_raw = get_variant_option_values(row)
        color_value = normalize_color(color_raw, main_valid)
        size_value = normalize_size(size_raw, size_valid)
        text = make_keyword_blob(row, group)
        profile = form_values["profile"] if form_values["profile"] != "自动识别" else infer_profile(text)
        profile_defaults = PROFILE_DEFAULTS.get(profile, {})

        row_map = {col["en"]: "" for col in columns if col["en"]}

        def put_by_base(base_cn: str, value):
            key = base_to_en.get(base_cn)
            if key:
                row_map[key] = value

        put_by_base("货号", handle)
        put_by_base("卖家SKU", str(row.get("Variant SKU", "") or "").strip())
        put_by_base("默认商品名称[en]", title)
        put_by_base("默认商品描述[en]", description)
        put_by_base("品牌", form_values["brand_code"])
        put_by_base("产地", form_values["origin_code"])
        put_by_base("商品IP", form_values["ip_character"])
        put_by_base("首图", main_img)
        put_by_base("方块图", square_img)
        put_by_base("色块图", main_img if form_values["copy_main_to_piece"] else "")
        put_by_base("库存[美国+PS3345241766]", row.get("Variant Inventory Qty", form_values["default_stock"]) if pd.notna(row.get("Variant Inventory Qty")) else form_values["default_stock"])

        grams = row.get("Variant Grams")
        if pd.notna(grams) and str(grams).strip() != "":
            weight = int(float(grams)) if form_values["weight_unit"] == "g" else round(float(grams) / 453.59237, 3)
        else:
            weight = form_values["default_weight"]
        put_by_base("重量", weight)
        put_by_base("重量单位", form_values["weight_unit"])
        put_by_base("长", form_values["package_length"])
        put_by_base("宽", form_values["package_width"])
        put_by_base("高", form_values["package_height"])
        put_by_base("长宽高单位", form_values["dimension_unit"])
        put_by_base("包装类型", form_values["package_type"])
        put_by_base("SKU图", variant_image or main_img)
        put_by_base("价格", row.get("Variant Price", ""))
        put_by_base("上架方式", form_values["shelf_way"])
        put_by_base("首次期望上架日期", form_values["hope_on_shelf_time"])
        put_by_base("尺寸表模板名称", form_values["size_chart_template_name"])

        main_attr = form_values["main_attribute"] or (sheet_meta["main_attrs"][0] if sheet_meta["main_attrs"] else "颜色(27)")
        second_attr = form_values["secondary_attribute_1"] or (sheet_meta["secondary_attrs"][1] if len(sheet_meta["secondary_attrs"]) > 1 else "尺寸(87)")
        third_attr = form_values["secondary_attribute_2"]
        count_value = form_values["set_count"] if form_values["set_count"] in count_valid else ""

        put_by_base("规格1（主规格）", main_attr)
        put_by_base("规格1内容", color_value)
        put_by_base("规格2", second_attr)
        put_by_base("规格2内容", size_value)
        put_by_base("规格3", third_attr)
        put_by_base("规格3内容", count_value if third_attr else "")

        for i in range(1, 11):
            put_by_base(f"细节图{i}", detail_imgs[i - 1] if i <= len(detail_imgs) else "")

        for attr_name, valid_vals in valid_options.items():
            key = base_to_en.get(attr_name)
            if key:
                row_map[key] = infer_attribute(attr_name, text, valid_vals, profile_defaults, form_values)

        output_rows.append(row_map)

        problems = []
        if not color_value:
            problems.append("颜色未映射到 SHEIN 有效值")
        if not size_value:
            problems.append("尺码未映射到 SHEIN 有效值")
        if not main_img:
            problems.append("缺少图片")
        if not title:
            problems.append("缺少标题")
        if detail_count >= 2 and (not row_map.get(base_to_en.get("细节图1", "")) or not row_map.get(base_to_en.get("细节图2", ""))):
            problems.append("细节图不足 2 张")

        report_rows.append({
            "Handle": handle,
            "SKU": str(row.get("Variant SKU", "") or "").strip(),
            "Profile": profile,
            "Color": color_value,
            "Size": size_value,
            "Issues": "；".join(problems),
        })

    output_df = pd.DataFrame(output_rows)
    report_df = pd.DataFrame(report_rows)
    return output_df, report_df


def apply_to_workbook(template_bytes: bytes, sheet_name: str, output_df: pd.DataFrame, report_df: pd.DataFrame) -> bytes:
    wb = load_workbook(BytesIO(template_bytes))
    ws = wb[sheet_name]

    # clear existing rows below header
    if ws.max_row >= 7:
        for row in ws.iter_rows(min_row=7, max_row=ws.max_row):
            for cell in row:
                cell.value = None

    headers = [ws.cell(3, c).value for c in range(1, ws.max_column + 1)]
    for r_idx, (_, row) in enumerate(output_df.iterrows(), start=7):
        for c_idx, header in enumerate(headers, start=1):
            if header and header in row.index:
                ws.cell(r_idx, c_idx).value = row[header]

    if "导入结果" in wb.sheetnames:
        result_ws = wb["导入结果"]
        if result_ws.max_row >= 2:
            for row in result_ws.iter_rows(min_row=2, max_row=result_ws.max_row):
                for cell in row:
                    cell.value = None
        # add a lightweight validation preview
        for c_idx, col_name in enumerate(report_df.columns, start=1):
            result_ws.cell(1, c_idx).value = col_name
        for r_idx, (_, rep_row) in enumerate(report_df.iterrows(), start=2):
            for c_idx, col_name in enumerate(report_df.columns, start=1):
                result_ws.cell(r_idx, c_idx).value = rep_row[col_name]

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio.getvalue()


st.set_page_config(page_title="Shopify → SHEIN V2", layout="wide")
st.title("Shopify → SHEIN 批量模板转换器 V2")
st.caption("更稳的列映射、规则预设、自动属性推断、上传前检查。")

with st.sidebar:
    st.header("1) 上传文件")
    shopify_file = st.file_uploader("Shopify CSV", type=["csv"])
    template_file = st.file_uploader("SHEIN 模板", type=["xlsx"])

if not shopify_file or not template_file:
    st.info("先上传 Shopify CSV 和 SHEIN 模板。")
    st.stop()

shopify_df = read_shopify_csv(shopify_file.getvalue())
template_meta = parse_template(template_file.getvalue())

with st.sidebar:
    st.header("2) 选择模板页")
    sheet_name = st.selectbox("SHEIN 分类页", template_meta["target_sheets"])

sheet_meta = template_meta["sheets"][sheet_name]
valid_options = sheet_meta["valid_options"]
origin_map = template_meta["origin_map"]

with st.sidebar:
    st.header("3) 基础设置")
    profile = st.selectbox("商品规则预设", ["自动识别"] + list(PROFILE_DEFAULTS.keys()))
    origin_display = st.selectbox("产地", [""] + list(origin_map.keys()))
    brand_code = st.text_input("品牌代码", "")
    ip_character = st.text_input("商品 IP", "")
    default_stock = st.number_input("默认库存", min_value=0, value=999)
    default_weight = st.number_input("默认重量", min_value=0.0, value=0.0, step=1.0)
    weight_unit = st.selectbox("重量单位", ["g", "lb"])
    size_chart_template_name = st.text_input("尺寸表模板名称", "")
    copy_main_to_square = st.checkbox("首图同步到方块图", value=True)
    copy_main_to_piece = st.checkbox("首图同步到色块图", value=False)
    detail_image_count = st.slider("自动填充细节图数量", min_value=2, max_value=10, value=2)
    package_type = st.text_input("包装类型", "")
    package_length = st.text_input("长", "")
    package_width = st.text_input("宽", "")
    package_height = st.text_input("高", "")
    dimension_unit = st.selectbox("长宽高单位", ["cm", "Inch", "Ft"])
    shelf_way = st.selectbox("上架方式", ["", "自动上架", "定时上架"])
    hope_on_shelf_time = st.text_input("首次期望上架日期", "")

st.subheader("4) 规格与属性规则")
left, mid, right = st.columns(3)
with left:
    main_attribute = st.selectbox("规格1（主规格）", sheet_meta["main_attrs"] or ["颜色(27)"])
    secondary_attribute_1 = st.selectbox("规格2", sheet_meta["secondary_attrs"] or ["尺寸(87)"])
    third_choices = [""] + (sheet_meta["secondary_attrs"] or [])
    secondary_attribute_2 = st.selectbox("规格3（可选）", third_choices, index=third_choices.index("件数(1001211)") if "件数(1001211)" in third_choices else 0)
    set_count = ""
    if secondary_attribute_2 == "件数(1001211)":
        set_count = st.selectbox("件数值", [""] + valid_options.get("件数", []))

with mid:
    material_default = st.selectbox("成分默认值", [""] + valid_options.get("成分", []), index=([""] + valid_options.get("成分", [])).index("棉") if "棉" in ([""] + valid_options.get("成分", [])) else 0)
    fit_default = st.selectbox("合身类型默认值", [""] + valid_options.get("合身类型", []), index=([""] + valid_options.get("合身类型", [])).index("合体") if "合体" in ([""] + valid_options.get("合身类型", [])) else 0)
    neck_default = st.selectbox("领型默认值", [""] + valid_options.get("领型", []), index=([""] + valid_options.get("领型", [])).index("小圆领") if "小圆领" in ([""] + valid_options.get("领型", [])) else 0)
    sleeve_default = st.selectbox("袖长默认值", [""] + valid_options.get("袖长", []), index=([""] + valid_options.get("袖长", [])).index("短袖") if "短袖" in ([""] + valid_options.get("袖长", [])) else 0)
    type_default = st.selectbox("类型默认值", [""] + valid_options.get("类型", []), index=([""] + valid_options.get("类型", [])).index("打底T恤") if "打底T恤" in ([""] + valid_options.get("类型", [])) else 0)

with right:
    tech_default = st.selectbox("工艺选项默认值", [""] + valid_options.get("工艺选项", []))
    scene_default = st.selectbox("场景默认值", [""] + valid_options.get("场景", []), index=([""] + valid_options.get("场景", [])).index("日常") if "日常" in ([""] + valid_options.get("场景", [])) else 0)
    feature_default = st.selectbox("特征默认值", [""] + valid_options.get("特征", []), index=([""] + valid_options.get("特征", [])).index("透气(功能性)") if "透气(功能性)" in ([""] + valid_options.get("特征", [])) else 0)
    care_default = st.selectbox("护理说明默认值", [""] + valid_options.get("护理说明/注意事项", []), index=([""] + valid_options.get("护理说明/注意事项", [])).index("可机洗,不可干洗") if "可机洗,不可干洗" in ([""] + valid_options.get("护理说明/注意事项", [])) else 0)
    season_default = st.selectbox("季节默认值", [""] + valid_options.get("季节", []), index=([""] + valid_options.get("季节", [])).index("春/夏/秋") if "春/夏/秋" in ([""] + valid_options.get("季节", [])) else 0)

form_values = {
    "profile": profile,
    "origin_code": origin_map.get(origin_display, ""),
    "brand_code": brand_code,
    "ip_character": ip_character,
    "default_stock": default_stock,
    "default_weight": default_weight,
    "weight_unit": weight_unit,
    "size_chart_template_name": size_chart_template_name,
    "copy_main_to_square": copy_main_to_square,
    "copy_main_to_piece": copy_main_to_piece,
    "detail_image_count": detail_image_count,
    "package_type": package_type,
    "package_length": package_length,
    "package_width": package_width,
    "package_height": package_height,
    "dimension_unit": dimension_unit,
    "shelf_way": shelf_way,
    "hope_on_shelf_time": hope_on_shelf_time,
    "main_attribute": main_attribute,
    "secondary_attribute_1": secondary_attribute_1,
    "secondary_attribute_2": secondary_attribute_2,
    "set_count": set_count,
    "成分": material_default,
    "合身类型": fit_default,
    "领型": neck_default,
    "袖长": sleeve_default,
    "类型": type_default,
    "工艺选项": tech_default,
    "场景": scene_default,
    "特征": feature_default,
    "护理说明/注意事项": care_default,
    "季节": season_default,
}

output_df, report_df = build_output_rows(shopify_df, sheet_meta, form_values)
output_bytes = apply_to_workbook(template_file.getvalue(), sheet_name, output_df, report_df)

st.subheader("5) 预览与检查")
a, b, c = st.columns(3)
a.metric("生成 SKU 行数", len(output_df))
b.metric("有问题的 SKU", int(report_df["Issues"].astype(str).str.len().gt(0).sum()))
c.metric("模板字段数", len([c for c in sheet_meta["columns"] if c["en"]]))

issues = report_df[report_df["Issues"].astype(str).str.strip() != ""]
if not issues.empty:
    st.warning("这些 SKU 仍建议检查后再上传。")
    st.dataframe(issues, use_container_width=True)
else:
    st.success("当前预览没有检测到明显缺失项。")

with st.expander("查看生成后的前 50 行"):
    st.dataframe(output_df.head(50), use_container_width=True)

st.download_button(
    "下载 SHEIN Excel（V2）",
    data=output_bytes,
    file_name="shein_filled_template_v2.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True,
)

csv_preview = report_df.to_csv(index=False).encode("utf-8-sig")
st.download_button(
    "下载检查报告 CSV",
    data=csv_preview,
    file_name="shein_validation_report.csv",
    mime="text/csv",
    use_container_width=True,
)
