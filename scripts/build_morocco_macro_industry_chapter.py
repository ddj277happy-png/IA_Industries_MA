from __future__ import annotations

import math
import csv
import os
import re
import shutil
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parents[1]
REPORT_DIR = ROOT / "reports" / "morocco_country_macro_background"
OUT = REPORT_DIR / "versions" / "morocco_country_macro_industry_background_zh.docx"
ASSETS = REPORT_DIR / "assets" / "figures"
DATA_DIR = ROOT / "data" / "morocco_country_macro_background" / "le_maroc_en_chiffres_2025"

FONT_REG = r"C:\Windows\Fonts\Noto Sans SC (TrueType).otf"
FONT_BOLD = r"C:\Windows\Fonts\Noto Sans SC Bold (TrueType).otf"

NAVY = "0B2545"
BLUE = "2E74B5"
DARK_BLUE = "1F4D78"
GRAY = "4A5568"
LIGHT_GRAY = "F2F4F7"
GRID = "D7DEE8"
GOLD = "B7791F"
GREEN = "2F855A"
RED = "9B1C1C"


SOURCE_NOTES = [
    "High Commission for Planning, Le Maroc en chiffres 2025, legal population by area of residence and by region/province, printed pp. 12-18; number of households, printed pp. 20-21. The 15-34 and 15-39 age groups are used here as labor-pool indicators. They measure demographic availability, not job-specific technical skill supply.",
    "High Commission for Planning, Le Maroc en chiffres 2025, number of households by area of residence and province/prefecture, printed pp. 20-21.",
    "High Commission for Planning, Le Maroc en chiffres 2025, National survey on Employment 2024, activity and unemployment rates, printed pp. 24-28.",
    "High Commission for Planning, Le Maroc en chiffres 2025, consumer prices index and industrial/energy/mining producer price index, printed pp. 44-48. The CPI is an urban consumer basket index with base 100 in 2017; a 2024 index of 118.7 means the measured basket is 18.7% above the 2017 base, while the variation rate is the change versus 2023. Producer price indices use the relevant producer-price basket for the sector and should not be read as project-specific input costs.",
    "Bank Al-Maghrib, Le Maroc en chiffres 2025, monetary aggregates and exchange rates for main currencies, printed pp. 118 and 122.",
    "High Commission for Planning, Le Maroc en chiffres 2025, GDP by sector and gross fixed capital formation, printed pp. 130 and 132.",
    "High Commission for Planning; Ministry of Industry and Economy, Le Maroc en chiffres 2025, industrial production index and industrial investment by main sectors, printed pp. 71 and 73. The industrial production index is an output-volume index with base 100 in 2015; an index of 157.6 means measured output is 57.6% above the 2015 base, and the year-on-year figure compares 2024 with 2023.",
    "Office des Changes, Le Maroc en chiffres 2025, trade exchange by product, major exports/imports, trade partners, and balance of payments, printed pp. 106-114.",
    "Ministry of Equipment and Water; Ministry of Transport and Logistic; National Office for Railways; National Agency of Ports; Tanger Med Port Authority; National Office of Airports, Le Maroc en chiffres 2025, transport indicators, printed pp. 86-94. NAP refers to the National Agency of Ports / Agence Nationale des Ports; the yearbook reports NAP-managed port traffic separately from Tanger Med.",
    "National Office of Electricity and Drinking Water; Ministry of Energy Transition and Sustainable Development, Le Maroc en chiffres 2025, energy production, petroleum products and primary energy consumption, printed pp. 66-67.",
    "Research file research/morocco_country_macro_background/notes/morocco-chinese-investment-company-map.md, compiled from COBCO project pages and listed-company announcements in research/morocco_country_macro_background/sources/morocco_chinese_investment/.",
]


PROJECTS = [
        ("中伟股份+Al Mada / COBCO", "电池材料 / Battery materials", "约尔夫拉斯法尔 / Jorf Lasfar", "一期4万吨；NMC前驱体、LFP正极、精炼、回收 / 40,000 t phase-1 unit; NMC precursor, LFP cathode, refining, recycling", "A"),
        ("国轩高科 / Gotion High-Tech", "电池 / Batteries", "拉巴特/盖尼特拉 / Rabat/Kenitra area", "20 GWh电池及配套项目；最高约EUR 12.8亿 / 20 GWh battery and supporting project; up to EUR 1.28bn", "A"),
        ("贝特瑞 / BTR New Material", "负极材料 / Anode materials", "丹吉尔科技城 / Tanger Tech", "6万吨锂电负极材料；最高RMB 26.18亿 / 60,000 t lithium battery anode materials; up to RMB 2.618bn", "A"),
        ("天赐材料 / Tinci Materials", "电解液/LiPF6 / Electrolyte/LiPF6", "约尔夫拉斯法尔 / Jorf Lasfar", "15万吨电解液及关键原料基地；MAD 25.76亿 / 150,000 t electrolyte and key raw-material base; MAD 2.576bn", "A"),
        ("海亮股份 / Hailiang", "铜材 / Copper materials", "丹吉尔科技城 / Tanger Tech", "铜合金、铜管、精密黄铜、锂电铜箔；USD 2.88亿 / Copper alloy, copper tube, precision brass, lithium battery copper foil; USD 288m", "A-"),
        ("森麒麟 / Sentury Tire", "轮胎 / Tires", "丹吉尔 / Tanger", "一期、二期各600万条乘用/轻卡子午胎/年 / Phase I and II each 6 mn passenger/light-truck radial tires/year", "A"),
        ("贵州轮胎 / Guizhou Tyre", "轮胎 / Tires", "丹吉尔科技城 / Tanger Tech", "600万条半钢子午胎/年；约USD 2.987亿 / 6 mn semi-steel radial tires/year; approx. USD 298.7m", "A-"),
        ("伯特利 / Bethel", "汽车安全/底盘 / Auto safety/chassis", "丹吉尔 / Tanger", "汽车底盘制造及销售；USD 7,500万 / Auto chassis manufacturing and sales; USD 75m", "A"),
        ("凯众股份 / Kaizhong", "聚氨酯/汽车零部件 / PU/auto parts", "丹吉尔科技城自由区 / Tanger Tech Free Zone", "聚氨酯材料和汽车零部件生产销售 / Polyurethane materials and auto parts production/sales", "A"),
        ("大业股份 / Daye", "轮胎供应链 / Tire supply chain", "摩洛哥基地 / Morocco base", "胎圈钢丝和钢帘线；规划各10万吨/年 / Bead wire and steel cord; 100,000 t/year each planned", "A-"),
    ]



REGION_CN = {
    "Casablanca-Settat": "卡萨布兰卡-塞塔特",
    "Rabat-Sale-Kenitra": "拉巴特-萨累-盖尼特拉",
    "Marrakech-Safi": "马拉喀什-萨菲",
    "Fes-Meknes": "非斯-梅克内斯",
    "Tanger-Tetouan-Al Hoceima": "丹吉尔-得土安-胡塞马",
    "Souss-Massa": "苏斯-马萨",
    "Beni Mellal-Khenifra": "贝尼迈拉勒-海尼夫拉",
    "L'Oriental": "东部大区",
    "Draa-Tafilalet": "德拉-塔菲拉勒特",
    "Laayoune-Sakia El Hamra": "阿尤恩-萨基亚-阿姆拉",
    "Guelmim-Oued Noun": "盖勒敏-努恩河",
    "Dakhla-Oued Ed-Dahab": "达赫拉-黄金谷",
    "South regions": "南部地区",
}

SECTOR_CN = {
    "Primary": "一产",
    "Secondary": "二产",
    "Tertiary": "三产",
    "Net taxes": "产品税净额",
    "Building": "建筑公建",
    "Industry": "工业",
    "Services": "服务",
    "Agriculture": "农林",
}

SEGMENT_CN = {
    "Auto": "汽车",
    "Chemical": "化工",
    "Pharma": "医药",
    "Rubber-plastic": "橡塑",
    "Food": "食品",
    "Electrical": "电气设备",
    "Electronics": "电子光学",
    "Total": "制造业整体",
    "Machinery": "机械设备",
    "Metallurgy": "冶金",
}

SEGMENT_EN = {
    "Total": "Mfg. total",
}

TRADE_PRODUCT_CN = {
    "Food": "食品饮料",
    "Energy": "能源润滑",
    "Raw": "原料",
    "Semi": "半成品",
    "Equipment": "设备",
    "Consumer": "消费品",
}

MAJOR_ITEM_CN = {
    "Fertilizers": "肥料",
    "Electric wires/cables": "电线电缆",
    "Ready-to-wear": "成衣",
    "Car parts": "汽车零部件",
    "Phosphoric acid": "磷酸",
    "Tomatoes": "番茄",
    "Crustaceans/molluscs": "甲壳类及软体动物",
    "Electronic components": "电子元件",
    "Diesel/fuel oil": "柴油/燃料油",
    "Tourist vehicles": "乘用车",
    "Plastic materials": "塑料材料",
    "Petroleum gas": "石油气",
    "Wheat": "小麦",
    "Circuit apparatus": "电路设备",
    "Chemical products": "化工产品",
}

COUNTRY_CN = {
    "Spain": "西班牙",
    "France": "法国",
    "Italy": "意大利",
    "Germany": "德国",
    "UK": "英国",
    "India": "印度",
    "USA": "美国",
    "Turkey": "土耳其",
    "China": "中国",
}


def csv_rows(name: str) -> list[dict[str, str]]:
    with (DATA_DIR / name).open("r", encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def num(row: dict[str, str]) -> float:
    return float(row["value"])


def label(cn: str, en: str) -> str:
    return f"{cn} / {en}"


def region_label(en: str) -> str:
    return label(REGION_CN.get(en, en), en)


def note_value(note: str, prefix: str) -> str:
    return note.removeprefix(prefix).strip() if note.startswith(prefix) else note


def format_logistics_value(row: dict[str, str]) -> str:
    value = num(row)
    unit = row["unit"]
    if unit == "km":
        return f"{value:,.0f} km"
    if unit == "million tonnes":
        return f"{value:g} mn tonnes"
    if unit == "tonnes":
        return f"{value:,.0f} tonnes"
    return f"{value:g} {unit}"


def load_le_maroc_data(project_rows: list[tuple[str, str, str, str, str]]) -> dict:
    pop_rows = csv_rows("population_regions_2024.csv")
    national = {r["indicator"]: num(r) for r in pop_rows if r["category"] == "national"}
    region_values: dict[str, dict[str, float]] = {}
    for r in pop_rows:
        if r["category"] != "region":
            continue
        region_values.setdefault(r["region_or_country"], {})[r["indicator"]] = num(r)
    regions = [
        (region_label(en), vals["population_m"], vals["households_m"])
        for en, vals in region_values.items()
    ]

    labor_rows = csv_rows("labor_rates_2024.csv")
    labor: dict[str, dict[str, float] | list[tuple[str, float]]] = {"urban": {}, "rural": {}}
    labor_key = {
        "activity_rate": "activity",
        "unemployment_rate": "unemployment",
        "male_activity_rate": "male_activity",
        "female_activity_rate": "female_activity",
        "male_unemployment_rate": "male_unemp",
        "female_unemployment_rate": "female_unemp",
    }
    for r in labor_rows:
        area = r["region_or_country"].lower()
        labor[area][labor_key[r["indicator"]]] = num(r)
    labor["urban_unemp_region"] = [
        (region_label(r["region_or_country"]), num(r))
        for r in csv_rows("urban_unemployment_regions_2024.csv")
    ]

    price_rows = csv_rows("price_indices_2024.csv")
    prices = []
    for r in price_rows:
        if r["indicator"] != "index_level":
            continue
        yoy = next(
            y for y in price_rows
            if y["indicator"] == "yoy_change" and y["indicator_en"] == r["indicator_en"]
        )
        prices.append((label(r["indicator_cn"], r["indicator_en"]), num(r), num(yoy)))

    fx_rows = csv_rows("exchange_rates_dec_2024.csv")
    fx = []
    for code in ["EUR", "USD", "GBP", "CHF", "JPY"]:
        rows = [r for r in fx_rows if r["category"] == code]
        r2024 = next(r for r in rows if r["year"] == "2024")
        r2023 = next(r for r in rows if r["year"] == "2023")
        unit = "100 JPY" if code == "JPY" else f"1 {code}"
        fx.append((code, unit, num(r2024), num(r2023), note_value(r2024["notes"], "entry_relevance=")))

    gdp_rows = csv_rows("gdp_gfcf_2024.csv")
    gdp = {
        "chained_2024": [
            (label(SECTOR_CN[r["region_or_country"]], r["region_or_country"]), num(r))
            for r in gdp_rows if r["category"] == "gdp_sector"
        ],
        "growth": [
            (r["region_or_country"], num(r))
            for r in gdp_rows if r["category"] == "gdp_growth"
        ],
        "gfcf": [
            (label(SECTOR_CN[r["region_or_country"]], r["region_or_country"]), num(r))
            for r in gdp_rows if r["category"] == "gfcf_product"
        ],
    }

    manuf_rows = csv_rows("manufacturing_indices_2024.csv")
    manufacturing = []
    for r in manuf_rows:
        if r["indicator"] != "production_index":
            continue
        yoy = next(
            y for y in manuf_rows
            if y["indicator"] == "yoy_change" and y["region_or_country"] == r["region_or_country"]
        )
        en = r["region_or_country"]
        manufacturing.append((label(SEGMENT_CN[en], SEGMENT_EN.get(en, en)), num(r), num(yoy)))

    trade_rows = csv_rows("trade_products_2024.csv")
    trade_products = []
    for en in ["Food", "Energy", "Raw", "Semi", "Equipment", "Consumer"]:
        rows = [r for r in trade_rows if r["region_or_country"] == en]
        imports = next(r for r in rows if r["indicator"] == "import_value")
        exports = next(r for r in rows if r["indicator"] == "export_value")
        trade_products.append((label(TRADE_PRODUCT_CN[en], en), num(imports), num(exports)))

    major_rows = csv_rows("major_exports_imports_2024.csv")
    major_exports = [
        (label(MAJOR_ITEM_CN[r["region_or_country"]], r["region_or_country"]), num(r))
        for r in major_rows if r["category"] == "major_export"
    ]
    major_imports = [
        (label(MAJOR_ITEM_CN[r["region_or_country"]], r["region_or_country"]), num(r))
        for r in major_rows if r["category"] == "major_import"
    ]

    partner_rows = csv_rows("trade_partners_2024.csv")
    trade_partners = []
    for en in ["Spain", "France", "Italy", "Germany", "UK", "India", "USA", "Turkey", "China"]:
        rows = [r for r in partner_rows if r["region_or_country"] == en]
        exp = next(r for r in rows if r["indicator"] == "export_share")
        imp = next(r for r in rows if r["indicator"] == "import_share")
        trade_partners.append((label(COUNTRY_CN[en], en), num(exp), num(imp)))

    energy_rows = csv_rows("energy_2024.csv")
    energy = {
        "electricity": [
            (label(r["indicator_cn"], r["indicator_en"]), num(r))
            for r in energy_rows if r["category"] == "electricity_source"
        ],
        "primary": [
            (label(r["indicator_cn"], r["indicator_en"]), num(r))
            for r in energy_rows if r["category"] == "primary_energy"
        ],
        "petroleum_sales_total": next(num(r) for r in energy_rows if r["indicator"] == "petroleum_sales_total"),
    }

    logistics = []
    for r in csv_rows("transport_logistics_2024.csv"):
        if r["indicator"] == "highway_network":
            continue
        logistics_label = label(r["indicator_cn"], r["indicator_en"])
        if r["indicator"] == "nap_ports_cargo":
            logistics_label = "NAP管理港口[9] / NAP managed ports"
        logistics.append((logistics_label, format_logistics_value(r), note_value(r["notes"], "implication=")))

    return {
        "population": {
            "total": national["total_population"],
            "urban": national["urban_population"],
            "rural": national["rural_population"],
            "households": national["total_households"],
            "age_15_34_m": national["population_15_34_m"],
            "age_15_39_m": national["population_15_39_m"],
        },
        "regions": regions,
        "labor": labor,
        "prices": prices,
        "fx": fx,
        "gdp": gdp,
        "manufacturing_index": manufacturing,
        "trade_products": trade_products,
        "major_exports": major_exports,
        "major_imports": major_imports,
        "trade_partners": trade_partners,
        "energy": energy,
        "logistics": logistics,
        "projects": project_rows,
    }


DATA = load_le_maroc_data(PROJECTS)


def font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    path = FONT_BOLD if bold and Path(FONT_BOLD).exists() else FONT_REG
    return ImageFont.truetype(path, size=size)


def rgb(hex_color: str) -> tuple[int, int, int]:
    hex_color = hex_color.replace("#", "")
    return tuple(int(hex_color[i : i + 2], 16) for i in (0, 2, 4))


def draw_wrapped(draw: ImageDraw.ImageDraw, text: str, xy: tuple[int, int], fnt, fill, width: int, line_gap: int = 4) -> int:
    words = text.split(" ")
    lines: list[str] = []
    cur = ""
    for w in words:
        trial = (cur + " " + w).strip()
        if draw.textlength(trial, font=fnt) <= width or not cur:
            cur = trial
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    x, y = xy
    for line in lines:
        draw.text((x, y), line, font=fnt, fill=fill)
        y += fnt.size + line_gap
    return y


def draw_chart_title(draw: ImageDraw.ImageDraw, title: str, y: int = 34) -> int:
    parts = title.split("\n", 1)
    draw.text((60, y), parts[0], font=font(32, True), fill=rgb(NAVY))
    if len(parts) > 1:
        draw.text((60, y + 40), parts[1], font=font(22), fill=rgb(GRAY))
        return y + 78
    return y + 50


def save_bar_chart(path: Path, title: str, data: list[tuple[str, float]], unit: str = "", color: str = BLUE, max_value: float | None = None):
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), "white")
    d = ImageDraw.Draw(img)
    top = draw_chart_title(d, title) + 28
    left, right, bottom = 430, 1510, 820
    maxv = max_value or max(v for _, v in data) * 1.08
    row_h = (bottom - top) / len(data)
    for i, (label, value) in enumerate(data):
        y = top + i * row_h + 10
        d.text((60, int(y + 6)), label, font=font(24), fill=rgb(GRAY))
        bw = int((right - left) * value / maxv)
        d.rounded_rectangle([left, int(y), left + bw, int(y + row_h * 0.58)], radius=8, fill=rgb(color))
        d.text((left + bw + 12, int(y + 2)), f"{value:,.1f}{unit}", font=font(23, True), fill=rgb(NAVY))
        d.line((left, int(y + row_h * 0.72), right, int(y + row_h * 0.72)), fill=rgb("EEF2F7"), width=1)
    d.text((60, 852), "资料来源 / Source: Le Maroc en chiffres 2025; compiled for market-entry analysis.", font=font(19), fill=rgb(GRAY))
    img.save(path)


def save_grouped_bar(path: Path, title: str, data: list[tuple[str, float, float]], series: tuple[str, str], unit: str = "%"):
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), "white")
    d = ImageDraw.Draw(img)
    top = draw_chart_title(d, title) + 28
    left, right, bottom = 270, 1510, 735
    maxv = max(max(a, b) for _, a, b in data) * 1.18
    group_w = (right - left) / len(data)
    for grid in range(0, int(maxv) + 1, 10):
        x = left + (right - left) * grid / maxv
        d.line((x, top, x, bottom), fill=rgb("EDF2F7"), width=1)
        d.text((x - 8, bottom + 8), str(grid), font=font(17), fill=rgb(GRAY))
    for i, (label, a, b) in enumerate(data):
        base_y = top + i * 0
        x0 = left + i * group_w + 22
        bar_w = min(44, group_w * 0.28)
        a_h = (bottom - top) * a / maxv
        b_h = (bottom - top) * b / maxv
        d.rectangle([x0, bottom - a_h, x0 + bar_w, bottom], fill=rgb(BLUE))
        d.rectangle([x0 + bar_w + 10, bottom - b_h, x0 + 2 * bar_w + 10, bottom], fill=rgb(GOLD))
        d.text((x0 - 8, bottom - a_h - 27), f"{a:.1f}", font=font(16), fill=rgb(NAVY))
        d.text((x0 + bar_w + 5, bottom - b_h - 27), f"{b:.1f}", font=font(16), fill=rgb(NAVY))
        d.text((x0 - 20, bottom + 38), label, font=font(18), fill=rgb(GRAY))
    d.rectangle([60, 790, 84, 814], fill=rgb(BLUE))
    d.text((95, 786), series[0], font=font(22), fill=rgb(GRAY))
    d.rectangle([330, 790, 354, 814], fill=rgb(GOLD))
    d.text((365, 786), series[1], font=font(22), fill=rgb(GRAY))
    d.text((60, 852), "资料来源 / Source: Le Maroc en chiffres 2025.", font=font(19), fill=rgb(GRAY))
    img.save(path)


def save_population_chart(path: Path):
    data = DATA["regions"][:8]
    w, h = 1700, 980
    img = Image.new("RGB", (w, h), "white")
    d = ImageDraw.Draw(img)
    title_bottom = draw_chart_title(d, "地区人口与家庭户数：制造业选址首先是劳动力和城市服务半径问题\nRegional population and households: labor pool and urban-service radius drive site selection", 34)
    left, top, right, bottom = 490, title_bottom + 35, 1570, 850
    maxv = max(pop for _, pop, _ in data) * 1.12
    row_h = (bottom - top) / len(data)
    for i, (label, pop, hh) in enumerate(data):
        y = top + i * row_h + 8
        if " / " in label:
            cn_label, en_label = label.split(" / ", 1)
            d.text((60, int(y - 2)), cn_label, font=font(21, True), fill=rgb(GRAY))
            d.text((60, int(y + 25)), en_label, font=font(17), fill=rgb(GRAY))
        else:
            d.text((60, int(y + 8)), label, font=font(23), fill=rgb(GRAY))
        pop_w = int((right - left) * pop / maxv)
        hh_w = int((right - left) * hh / maxv)
        d.rounded_rectangle([left, int(y), left + pop_w, int(y + 29)], radius=7, fill=rgb(BLUE))
        d.rounded_rectangle([left, int(y + 36), left + hh_w, int(y + 61)], radius=7, fill=rgb(GOLD))
        d.text((left + pop_w + 10, int(y - 2)), f"{pop:.2f}m", font=font(18), fill=rgb(NAVY))
        d.text((left + hh_w + 10, int(y + 31)), f"{hh:.2f}m HH", font=font(18), fill=rgb(NAVY))
    d.rectangle([60, 895, 84, 919], fill=rgb(BLUE))
    d.text((95, 891), "人口 / Population", font=font(21), fill=rgb(GRAY))
    d.rectangle([270, 895, 294, 919], fill=rgb(GOLD))
    d.text((305, 891), "家庭户 / Households", font=font(21), fill=rgb(GRAY))
    img.save(path)


def save_population_pyramid(path: Path):
    import pypdfium2 as pdfium

    pdf_path = ROOT / "research" / "sources" / "le maroc en chiffres" / "Le Maroc en chiffres, 2025 (version arabe & anglaise).pdf"
    pdf = pdfium.PdfDocument(str(pdf_path))
    page = pdf[24]  # PDF page 25: Age Pyramid (Year 2024).
    rendered = page.render(scale=2).to_pil().convert("RGB")
    cropped = rendered.crop((0, 40, rendered.width, 1085))
    cropped.save(path)


def save_unemployment_map(path: Path):
    data = DATA["labor"]["urban_unemp_region"]
    w, h = 1700, 930
    img = Image.new("RGB", (w, h), "white")
    d = ImageDraw.Draw(img)
    draw_chart_title(
        d,
        "城市失业率高位地区：招聘窗口集中在东部、南部和内陆城市群\nUrban unemployment hotspots: hiring window clusters in eastern, southern and inland urban regions",
        34,
    )

    rank_x, panel_y = 70, 142
    rank_w, panel_h = 760, 650
    map_panel_x, map_panel_w = 875, 755
    d.rounded_rectangle([rank_x, panel_y, rank_x + rank_w, panel_y + panel_h], radius=18, fill=rgb("F8FAFC"), outline=rgb(GRID), width=2)
    d.rounded_rectangle([map_panel_x, panel_y, map_panel_x + map_panel_w, panel_y + panel_h], radius=18, fill=rgb("F8FAFC"), outline=rgb(GRID), width=2)

    base_path = ROOT / "research" / "sources" / "morocco_maps" / "user_numbered_morocco_regions_map.png"
    base = Image.open(base_path).convert("RGB")
    base = base.resize((500, int(base.height * 500 / base.width)))
    base_x = map_panel_x + int((map_panel_w - base.width) / 2)
    base_y = panel_y + 108
    img.paste(base, (base_x, base_y))

    d.text((rank_x + 28, panel_y + 24), "城市失业率排名 / Urban unemployment ranking", font=font(25, True), fill=rgb(NAVY))
    d.text((rank_x + 28, panel_y + 60), "恢复普通排名图，不叠加地图 / Restored ranked chart; no map overlay", font=font(16), fill=rgb(GRAY))

    def color_for(v: float) -> str:
        if v >= 20:
            return RED
        if v >= 17:
            return GOLD
        return BLUE

    d.text((map_panel_x + 28, panel_y + 24), "行政区划编号图 / Numbered administrative map", font=font(25, True), fill=rgb(NAVY))
    d.text((map_panel_x + 28, panel_y + 60), "右图为行政区编号参照，不对应左侧失业率排名 / Region numbers do not equal unemployment ranks", font=font(14), fill=rgb(GRAY))

    left_x = rank_x + 28
    bar_left, bar_right = left_x + 365, rank_x + rank_w - 42
    top = 236
    row_h = 48
    maxv = max(v for _, v in data) * 1.05
    for i, (label, value) in enumerate(data):
        y = top + i * row_h
        cn, en = label.split(" / ", 1)
        d.text((left_x, y - 3), cn, font=font(18, True), fill=rgb(NAVY))
        d.text((left_x, y + 19), en, font=font(13), fill=rgb(GRAY))
        d.rounded_rectangle([bar_left, y + 6, bar_right, y + 30], radius=7, fill=rgb("E2E8F0"))
        bw = int((bar_right - bar_left) * value / maxv)
        d.rounded_rectangle([bar_left, y + 6, bar_left + bw, y + 30], radius=7, fill=rgb(color_for(value)))
        d.text((bar_left + bw + 12, y + 2), f"{value:.1f}%", font=font(20, True), fill=rgb(NAVY))

    d.text((70, 858), "资料来源 / Source: unemployment data from HCP yearbook p.27. Administrative map is used as a region reference only.", font=font(18), fill=rgb(GRAY))
    img.save(path)


def save_price_chart(path: Path):
    data = [(name, idx) for name, idx, _ in DATA["prices"]]
    save_bar_chart(path, "价格与成本指数：2024年通胀温和，但食品、交通和服务成本仍需分项核验\nPrice and cost indices: headline inflation is mild, but cost items still need separate checks", data, "", BLUE, 150)


def save_gdp_chart(path: Path):
    w, h = 1600, 900
    img = Image.new("RGB", (w, h), "white")
    d = ImageDraw.Draw(img)
    draw_chart_title(d, "GDP与固定资本形成：制造业承接能力来自工业投资和二产恢复\nGDP and GFCF: manufacturing capacity depends on industrial investment and secondary-sector recovery", 34)
    colors = [BLUE, GOLD, GREEN, "718096"]
    vals = DATA["gdp"]["chained_2024"]
    total = sum(v for _, v in vals)
    cx, cy, r = 410, 460, 250
    start = -90
    for (label, value), c in zip(vals, colors):
        end = start + 360 * value / total
        d.pieslice([cx - r, cy - r, cx + r, cy + r], start, end, fill=rgb(c), outline="white", width=3)
        start = end
    y = 190
    for (label, value), c in zip(vals, colors):
        d.rectangle([760, y, 790, y + 30], fill=rgb(c))
        d.text((810, y - 4), f"{label}: {value/1000:.1f} bn MAD chained / 链式价", font=font(23), fill=rgb(NAVY))
        y += 58
    gfcf = DATA["gdp"]["gfcf"]
    maxv = max(v for _, v in gfcf)
    y = 520
    d.text((760, 465), "2024固定资本形成 / GFCF by product", font=font(26, True), fill=rgb(NAVY))
    for label, value in gfcf:
        bw = int(610 * value / maxv)
        d.text((760, y), label, font=font(22), fill=rgb(GRAY))
        d.rounded_rectangle([1030, y, 1030 + bw, y + 28], radius=7, fill=rgb(BLUE if label == "Industry" else "A0AEC0"))
        d.text((1040 + bw, y - 2), f"{value/1000:.1f} bn", font=font(20), fill=rgb(NAVY))
        y += 55
    d.text((60, 842), "资料来源 / Source: HCP, Le Maroc en chiffres 2025, GDP and GFCF tables.", font=font(19), fill=rgb(GRAY))
    img.save(path)


def save_manufacturing_heatmap(path: Path):
    w, h = 1600, 520
    img = Image.new("RGB", (w, h), "white")
    d = ImageDraw.Draw(img)
    draw_chart_title(d, "制造业细分指数：汽车、化工和电子相关环节是进入报告的行业主线\nManufacturing indices: automotive, chemical and electronics-related segments anchor the entry thesis", 34)
    data = DATA["manufacturing_index"]
    left, top = 70, 145
    cell_w, cell_h = 285, 108
    max_idx = max(v for _, v, _ in data)
    min_idx = min(v for _, v, _ in data)
    for i, (label, idx, growth) in enumerate(data):
        row, col = divmod(i, 5)
        x, y = left + col * (cell_w + 18), top + row * (cell_h + 22)
        t = (idx - min_idx) / (max_idx - min_idx)
        base = int(235 - 95 * t)
        fill = (base, int(244 - 60 * t), int(255 - 35 * t))
        d.rounded_rectangle([x, y, x + cell_w, y + cell_h], radius=14, fill=fill, outline=rgb(GRID), width=2)
        d.text((x + 16, y + 13), label, font=font(20, True), fill=rgb(NAVY))
        d.text((x + 16, y + 49), f"指数 {idx:.1f}", font=font(22, True), fill=rgb(DARK_BLUE))
        d.text((x + 156, y + 53), f"同比 {growth:+.1f}%", font=font(18), fill=rgb(GREEN if growth >= 0 else RED))
    d.text((60, 470), "注 / Note: 同比 / year-on-year = 2024 change vs. 2023. 资料来源 / Source: HCP, industrial production index, base 2015=100.", font=font(18), fill=rgb(GRAY))
    img.save(path)


def save_trade_chart(path: Path):
    w, h = 1600, 940
    img = Image.new("RGB", (w, h), "white")
    d = ImageDraw.Draw(img)
    draw_chart_title(d, "进出口结构：出口平台成立，但设备、能源和中间品进口依赖仍高\nTrade structure: export-platform logic exists, but equipment, energy and intermediates remain import-heavy", 34)
    data = DATA["trade_products"]
    left, top, right = 360, 150, 1510
    maxv = max(max(i, e) for _, i, e in data) * 1.1
    row_h = 96
    for n in range(0, int(maxv) + 1, 50_000):
        x = left + (right - left) * n / maxv
        d.line((x, top - 12, x, top + row_h * len(data)), fill=rgb("EDF2F7"), width=1)
        d.text((x - 22, top + row_h * len(data) + 12), f"{n//1000}", font=font(17), fill=rgb(GRAY))
    for i, (label, imports, exports) in enumerate(data):
        y = top + i * row_h
        d.text((60, y + 10), label, font=font(23), fill=rgb(GRAY))
        iw = int((right - left) * imports / maxv)
        ew = int((right - left) * exports / maxv)
        d.rounded_rectangle([left, y + 6, left + iw, y + 34], radius=7, fill=rgb(BLUE))
        d.rounded_rectangle([left, y + 44, left + ew, y + 72], radius=7, fill=rgb(GOLD))
        d.text((left + iw + 8, y + 4), f"{imports/1000:.1f}bn", font=font(18), fill=rgb(NAVY))
        d.text((left + ew + 8, y + 42), f"{exports/1000:.1f}bn", font=font(18), fill=rgb(NAVY))
    d.rectangle([60, 830, 84, 854], fill=rgb(BLUE))
    d.text((95, 826), "进口 / Imports", font=font(22), fill=rgb(GRAY))
    d.rectangle([270, 830, 294, 854], fill=rgb(GOLD))
    d.text((305, 826), "出口 / Exports", font=font(22), fill=rgb(GRAY))
    d.text((60, 884), "单位 / Unit: billion MAD; 资料来源 / Source: Office des Changes, Le Maroc en chiffres 2025.", font=font(19), fill=rgb(GRAY))
    img.save(path)


def save_energy_chart(path: Path):
    data = [(label, value) for label, value in DATA["energy"]["primary"]]
    save_bar_chart(path, "一次能源消费：电池材料和化工项目需要把电力结构、水和燃料作为选址变量\nPrimary energy consumption: power mix, water and fuel are site-selection variables", data, " ktoe", GREEN)


def set_cell_text(cell, text, bold=False, color=NAVY, size=8.5, align=WD_ALIGN_PARAGRAPH.LEFT):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(str(text))
    set_run_font(r, size=size, bold=bold, color=color)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def set_run_font(run, name="Noto Sans SC", size=None, color=None, bold=None, italic=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:ascii"), name)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), name)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    if size is not None:
        run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def set_para_style(paragraph, before=0, after=6, line=1.10):
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = line


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=80, start=120, bottom=80, end=120):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    mar = tc_pr.first_child_found_in("w:tcMar")
    if mar is None:
        mar = OxmlElement("w:tcMar")
        tc_pr.append(mar)
    for m, v in [("top", top), ("start", start), ("bottom", bottom), ("end", end)]:
        node = mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_table_width(table, widths):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    total = sum(widths)
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(total))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), "120")
    tbl_ind.set(qn("w:type"), "dxa")
    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            cell.width = widths[idx]
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(widths[idx]))
            tc_w.set(qn("w:type"), "dxa")
            set_cell_margins(cell)


def add_table(doc, headers, rows, widths, font_size=8.2):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    set_table_width(table, widths)
    center_header_tokens = (
        "数据", "2024", "2023", "变动", "份额", "出口额", "进口额", "货币",
        "Key data", "data", "Dec.", "Change", "share", "exports", "imports",
    )
    center_cols = {
        i for i, h in enumerate(headers)
        if any(token in str(h) for token in center_header_tokens)
    }
    tr_pr = table.rows[0]._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)
    for i, h in enumerate(headers):
        shade_cell(table.rows[0].cells[i], LIGHT_GRAY)
        set_cell_text(table.rows[0].cells[i], h, bold=True, size=font_size, color=NAVY, align=WD_ALIGN_PARAGRAPH.CENTER)
    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            align = WD_ALIGN_PARAGRAPH.CENTER if i == 0 or i in center_cols or is_numeric_like(val) else WD_ALIGN_PARAGRAPH.LEFT
            set_cell_text(cells[i], val, size=font_size, color="111827", align=align)
    return table


def is_numeric_like(value) -> bool:
    if isinstance(value, (int, float)):
        return True
    s = str(value).strip()
    if not s or len(s) > 42:
        return False
    if any(ch in s for ch in "；。？！"):
        return False
    return bool(re.fullmatch(r"[+\-]?\d[\d,]*(\.\d+)?\s*(%|bn|mn|km|tonnes|ktoe|MAD|USD|EUR|RMB|GWh|m|HH)?", s))


def add_figure(doc, path: Path, alt_text: str, width: float = 6.5):
    shape = doc.add_picture(str(path), width=Inches(width))
    doc_pr = shape._inline.docPr
    doc_pr.set("title", alt_text[:250])
    doc_pr.set("descr", alt_text[:250])
    return shape


def add_source(doc, text):
    p = doc.add_paragraph()
    set_para_style(p, before=2, after=6, line=1.0)
    r = p.add_run("资料来源：" + text)
    set_run_font(r, size=8.5, color=GRAY)


def add_caption(doc, label, source_note=None):
    p = doc.add_paragraph()
    set_para_style(p, before=2, after=3, line=1.0)
    r = p.add_run(label)
    set_run_font(r, size=9, bold=True, color=DARK_BLUE)
    if source_note:
        p2 = doc.add_paragraph()
        set_para_style(p2, before=0, after=6, line=1.0)
        r2 = p2.add_run("资料来源：" + source_note)
        set_run_font(r2, size=8.5, color=GRAY)


def add_marker(paragraph, num):
    r = paragraph.add_run(f"[{num}]")
    set_run_font(r, size=8, color=DARK_BLUE)
    r.font.superscript = True


def para(doc, text="", marker=None, bold_lead=None):
    p = doc.add_paragraph()
    set_para_style(p)
    if bold_lead and text.startswith(bold_lead):
        r = p.add_run(bold_lead)
        set_run_font(r, bold=True, color=NAVY)
        r2 = p.add_run(text[len(bold_lead):])
        set_run_font(r2)
    else:
        r = p.add_run(text)
        set_run_font(r)
    if marker:
        add_marker(p, marker)
    return p


def heading(doc, text, level=1):
    p = doc.add_paragraph(style=f"Heading {level}")
    p.text = ""
    r = p.add_run(text)
    set_run_font(r, size={1: 16, 2: 13, 3: 12}[level], bold=True, color=BLUE if level < 3 else DARK_BLUE)
    set_para_style(p, before={1: 16, 2: 12, 3: 8}[level], after={1: 8, 2: 6, 3: 4}[level], line=1.10)
    return p


def bullet(doc, text, marker=None):
    p = doc.add_paragraph(style="List Bullet")
    set_para_style(p, after=4, line=1.167)
    r = p.add_run(text)
    set_run_font(r)
    if marker:
        add_marker(p, marker)
    return p


def add_callout(doc, title, lines):
    rows = [[title + "\n" + "\n".join(lines)]]
    table = add_table(doc, [""], rows, [9360], font_size=9.5)
    shade_cell(table.rows[0].cells[0], "E8EEF5")
    shade_cell(table.rows[1].cells[0], "F8FAFC")
    set_cell_text(table.rows[0].cells[0], title, bold=True, color=NAVY, size=10)
    set_cell_text(table.rows[1].cells[0], "\n".join(lines), color="111827", size=9.5)
    return table


def build_assets():
    if ASSETS.exists():
        shutil.rmtree(ASSETS)
    ASSETS.mkdir(parents=True)
    save_population_chart(ASSETS / "fig1_population_households.png")
    save_population_pyramid(ASSETS / "fig1a_population_pyramid.png")
    save_grouped_bar(
        ASSETS / "fig2_labor.png",
        "劳动力信号：青年和女性就业压力可转化为制造业招聘窗口，但培训是约束\nLabor signals: youth and female job pressure can support hiring, but training is the constraint",
        [("城市 / Urban", DATA["labor"]["urban"]["activity"], DATA["labor"]["urban"]["unemployment"]),
         ("农村 / Rural", DATA["labor"]["rural"]["activity"], DATA["labor"]["rural"]["unemployment"]),
         ("城市男性 / Urban male", DATA["labor"]["urban"]["male_activity"], DATA["labor"]["urban"]["male_unemp"]),
         ("城市女性 / Urban female", DATA["labor"]["urban"]["female_activity"], DATA["labor"]["urban"]["female_unemp"])],
        ("劳动参与率 / Activity rate", "失业率 / Unemployment rate"),
    )
    save_unemployment_map(ASSETS / "fig2b_urban_unemployment_map.png")
    save_price_chart(ASSETS / "fig3_prices.png")
    save_gdp_chart(ASSETS / "fig4_gdp_gfcf.png")
    save_manufacturing_heatmap(ASSETS / "fig5_manufacturing_heatmap.png")
    save_trade_chart(ASSETS / "fig6_trade_structure.png")
    save_bar_chart(ASSETS / "fig7_trade_partners_exports.png", "主要出口目的国份额：欧洲客户集中度决定交付和汇率管理优先级\nExport destination shares: European customer concentration drives delivery and FX priorities", [(x, y) for x, y, _ in DATA["trade_partners"][:8]], "%", GOLD, 25)
    save_energy_chart(ASSETS / "fig8_energy.png")


def configure_doc(doc):
    section = doc.sections[0]
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.72)
    section.left_margin = Inches(0.82)
    section.right_margin = Inches(0.82)
    section.header_distance = Inches(0.35)
    section.footer_distance = Inches(0.35)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Noto Sans SC"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Noto Sans SC")
    normal.font.size = Pt(10.2)
    normal.font.color.rgb = RGBColor.from_string("111827")
    normal.paragraph_format.space_after = Pt(5.2)
    normal.paragraph_format.line_spacing = 1.07

    for style_name in ["Heading 1", "Heading 2", "Heading 3"]:
        st = styles[style_name]
        st.font.name = "Noto Sans SC"
        st._element.rPr.rFonts.set(qn("w:eastAsia"), "Noto Sans SC")

    header = section.header
    hp = header.paragraphs[0]
    hp.text = ""
    hr = hp.add_run("摩洛哥市场进入报告 | 国家概况与宏观/行业背景")
    set_run_font(hr, size=8.5, color=GRAY)
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    footer = section.footer
    fp = footer.paragraphs[0]
    fp.text = ""
    fr = fp.add_run("资料底稿：Le Maroc en chiffres 2025；中企项目清单")
    set_run_font(fr, size=8, color=GRAY)
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER


def add_title_block(doc):
    p = doc.add_paragraph()
    set_para_style(p, before=10, after=5, line=1.0)
    r = p.add_run("摩洛哥国家概况与宏观/行业背景")
    set_run_font(r, size=22, bold=True, color=NAVY)
    table = add_table(
        doc,
        ["报告用途", "行业焦点", "核心数据源", "写作口径"],
        [["市场进入、选址、供应链与运营风险判断", "电池材料、轮胎、汽车零部件、铜材、电解液", "Le Maroc en chiffres 2025；中企公告/项目材料", "摩洛哥单国，不做区域横向比较"]],
        [2100, 2500, 2400, 2360],
        font_size=8.8,
    )
    shade_cell(table.rows[1].cells[0], "F8FAFC")
    shade_cell(table.rows[1].cells[1], "F8FAFC")
    shade_cell(table.rows[1].cells[2], "F8FAFC")
    shade_cell(table.rows[1].cells[3], "F8FAFC")


def add_portfolio_usage_section(doc):
    heading(doc, "0. 本背景篇如何用于行业报告 Portfolio", 1)
    para(doc, "本篇是后续摩洛哥行业报告的共同背景底稿，不是单个行业的可投性结论。它回答“摩洛哥是否具备出口型制造平台的基本条件”，并把后续行业篇需要复用的变量固定下来；具体行业准入、税务测算、项目IRR、客户认证、许可路径和最终选址必须在行业篇另行核验。")
    rows = [
        ("本篇回答\nAnswered here", "人口/劳动力、宏观成本、汇率、制造业基础、贸易结构、能源物流和已落地项目所形成的市场进入变量。"),
        ("本篇不回答\nNot answered here", "行业准入许可、税务优惠适用、外汇合规结论、项目IRR、客户订单、EHS审批和最终园区选择。"),
        ("行业篇应复用\nReuse in sector reports", "人口与用工、区域功能、港口物流、能源/水、汇率、进口依赖、出口目的地、已有中企项目矩阵。"),
        ("行业篇必须补充\nMust add by sector", "行业政策、客户结构、竞争格局、成本模型、许可/EHS、供应商清单、BOM本地化和客户审厂周期。"),
    ]
    add_table(doc, ["使用边界\nPortfolio use boundary", "操作口径\nOperating rule"], rows, [2200, 7160], font_size=8.0)
    add_source(doc, "本节为portfolio使用口径；统计数据底稿见 data/morocco_country_macro_background/le_maroc_en_chiffres_2025/*.csv。")


def add_dashboard(doc):
    heading(doc, "1. 进入判断摘要：摩洛哥作为出口型制造基地", 1)
    para(doc, "本章不把摩洛哥写成一般消费市场。2024年常住人口为3,682.8万人，其中城镇人口2,311.0万人，城镇化率约62.8%；这个规模足以支撑本地服务、招聘和部分消费需求，但不足以单独解释电池材料、轮胎和汽车零部件项目的大额投资。进入判断应从“出口型制造基地”出发：本地劳动力和基础设施用于生产组织，欧洲客户、非洲扩张和全球供应链重组才是收益来源。", 1)
    para(doc, "摩洛哥的投资吸引力来自多个变量叠加，单一优惠政策不足以解释项目进入逻辑。2024年GDP实际增长3.8%，二产增长4.2%，制造业生产指数升至122.7，汽车工业指数为157.6；外贸方面，出口4,563亿MAD、进口7,613亿MAD，说明出口平台已形成，但设备、能源、中间品和消费品进口依赖仍高。", 6)
    rows = [
        ("市场规模", "人口3,682.8万人；城镇2,311.0万人", "本地市场只能解释服务、招聘和部分消费需求；产能测算应以出口客户和区域供应链为主。"),
        ("劳动力", "城市15岁以上劳动参与率42.0%，失业率16.9%；城市女性失业率25.3%", "招聘窗口存在，但技术工、班组长、EHS和质量管理岗位需提前培训。"),
        ("成本", "2024 CPI 118.7，年变动0.9%；制造业生产价格指数117.6[4]", "总体通胀压力较温和，但食品、运输、住房和工业投入应分项建模。"),
        ("汇率", "2024年12月：EUR/MAD 10.494；USD/MAD 10.020", "欧元收入、美元采购或融资、人民币母公司报表之间会形成多币种敞口。"),
        ("制造业", "汽车工业指数157.6；化工154.8；电子/光学125.2", "已有制造业基础支持汽车链落地，但上游材料仍要核验进口依赖和能源约束。"),
        ("外贸", "出口4563亿MAD；进口7613亿MAD；欧盟出口占大头", "项目要按出口平台设计海运、报关、原产地和客户审厂流程。"),
        ("基础设施", "Tanger Med 2024年处理货物1.41亿吨；NAP港口9991万吨", "丹吉尔和Jorf Lasfar适合不同产品：前者偏汽车/集装箱，后者偏化工和大宗。"),
        ("能源/水", "电力需求45698百万kWh；一次能源中石油产品12400千吨油当量", "高能耗、高用水项目不能只看土地优惠；需核验电力接入、水源和排放许可。"),
    ]
    add_table(doc, ["进入变量\nEntry variable", "关键数据\nKey data", "投资含义\nInvestment implication"], rows, [1500, 2600, 5260], font_size=8.3)
    add_source(doc, "作者根据 Le Maroc en chiffres 2025 及本项目中企项目清单整理。")


def add_population_section(doc):
    heading(doc, "2. 人口、城市化与劳动力供给", 1)
    para(doc, "人口数据在本章用于判断选址和用工条件。卡萨布兰卡-塞塔特（Casablanca-Settat）、拉巴特-萨累-盖尼特拉（Rabat-Sale-Kenitra）、马拉喀什-萨菲（Marrakech-Safi）、非斯-梅克内斯（Fes-Meknes）和丹吉尔-得土安-胡塞马（Tanger-Tetouan-Al Hoceima）五个地区合计约2,621万人，占全国人口约71%；这些地区同时集中了主要城市服务、培训资源、港口或工业区。对制造项目而言，人口集中度意味着招聘、通勤、住房和供应商服务半径需要同步评估。", 1)
    add_figure(doc, ASSETS / "fig1_population_households.png", "地区人口与家庭户数横向条形图")
    add_caption(doc, "图1 / Figure 1 地区人口与家庭户数 / Regional population and households（2024年，百万 / million）", "HCP, Le Maroc en chiffres 2025, printed pp. 13-21.")
    para(doc, "2024年15-34岁人口约1,073.8万人，15-39岁人口约1,329.0万人。这个年龄结构对劳动密集型环节有利，但不能自动推导为“技术工充足”。电池材料、电解液、铜材、汽车电子和轮胎项目需要电气、机修、化工、质量管理和EHS人员；这些岗位通常由职业培训、内部培训和外派工程师共同补足。", 1)
    add_figure(doc, ASSETS / "fig1a_population_pyramid.png", "2024年人口金字塔", width=5.2)
    add_caption(doc, "图1A / Figure 1A 人口金字塔 / Age pyramid（2024年，千人 / thousands）", "HCP, Le Maroc en chiffres 2025, printed p. 23; rendered from the official PDF page for reference.")
    add_figure(doc, ASSETS / "fig2_labor.png", "城乡劳动参与率与失业率分组柱状图")
    add_caption(doc, "图2 / Figure 2 城乡劳动参与率与失业率 / Activity and unemployment rates by area（2024年，%）", "HCP National survey on Employment, Le Maroc en chiffres 2025, printed pp. 24-28.")
    para(doc, "劳动市场的主要信号是结构性错配。城市15岁以上劳动参与率为42.0%，失业率为16.9%；城市女性劳动参与率仅19.2%，失业率25.3%。这意味着企业在普工招聘上可能有供给窗口，但如果岗位要求倒班、化工安全、设备维护或质量体系经验，不能把总体失业率直接视为可用劳动力。")
    add_figure(doc, ASSETS / "fig2b_urban_unemployment_map.png", "城市失业率较高地区地图型排名图")
    add_caption(doc, "图2A / Figure 2A 城市失业率排名与行政区划编号图 / Urban unemployment ranking with numbered administrative map（2024年，%）", "Unemployment data: HCP National survey on Employment, Le Maroc en chiffres 2025, printed p. 27. Administrative map is used as a region reference only. South regions are reported as a combined HCP category.")


def add_macro_section(doc):
    heading(doc, "3. 宏观稳定性、价格与汇率环境", 1)
    para(doc, "成本环境不能只看总通胀。2024年城市CPI总指数为118.7，年度变动0.9%；食品及非酒精饮料指数129.2，交通119.6，餐饮酒店117.5，教育120.0。制造企业的直接成本还要看工资、宿舍、通勤、食堂、运输、包装和进口件，因此总CPI只能说明宏观压力温和，不能替代项目成本模型。", 4)
    add_figure(doc, ASSETS / "fig3_prices.png", "消费价格和工业生产价格指数横向条形图")
    add_caption(doc, "图3 / Figure 3 消费价格和工业生产价格指数 / Consumer and industrial producer price indices（2024年）", "HCP, Le Maroc en chiffres 2025, printed pp. 44-48.")
    para(doc, "工业生产价格指数显示，2024年制造业生产价格指数为117.6，同比下降1.0%；矿业指数100.3，基本持平。对进口设备和材料占比较高的项目，生产价格指数只能覆盖本地工业价格环境，不能覆盖海外采购、海运、关税、保险和汇率变动。")
    rows = []
    for code, unit, v2024, v2023, use in DATA["fx"]:
        change = (v2024 / v2023 - 1) * 100
        rows.append((unit, f"{v2024:.3f}", f"{v2023:.3f}", f"{change:+.1f}%", use))
    add_table(doc, ["货币\nCurrency", "2024年12月\nDec. 2024", "2023年12月\nDec. 2023", "变动\nChange", "进入判断\nEntry relevance"], rows, [1100, 1200, 1200, 900, 4960], font_size=8.2)
    add_source(doc, "Bank Al-Maghrib, Le Maroc en chiffres 2025, printed p. 122.")
    para(doc, "汇率风险应按现金流环节拆开。若设备以欧元采购、部分原材料以美元采购、销售合同以欧元或美元结算、母公司以人民币考核回报，则同一项目至少存在采购币种、销售币种、融资币种、纳税/账簿币种和利润汇回币种。主要触发点是利润形成、董事会分配、银行审查、换汇和汇出之间的时间差。")


def add_industry_section(doc):
    heading(doc, "4. 产业结构与制造业基础", 1)
    para(doc, "2024年按2014年基准链式价格计算，GDP为1,2869亿MAD，二产增加值为3,143.6亿MAD，制造业为1,907.1亿MAD；二产增长4.2%，制造业增长3.3%，建筑增长5.0%。这组数据说明摩洛哥具备一定工业承接基础，但制造业能力仍集中在若干已成型或正在集聚的链条。", 6)
    add_figure(doc, ASSETS / "fig4_gdp_gfcf.png", "GDP结构饼图和固定资本形成横向条形图")
    add_caption(doc, "图4 / Figure 4 GDP结构与固定资本形成 / GDP structure and gross fixed capital formation（2024年）", "HCP, Le Maroc en chiffres 2025, printed pp. 130 and 132.")
    para(doc, "固定资本形成显示，2024年工业固定资本形成总额为1,610.0亿MAD，建筑与公共工程为2,096.2亿MAD。这对汽车和新能源投资的含义是：工业投资基数已经存在，但项目落地仍取决于具体园区的电力接入、消防/EHS、危化品处理、海关便利和客户认证。")
    add_figure(doc, ASSETS / "fig5_manufacturing_heatmap.png", "制造业细分生产指数热力图")
    add_caption(doc, "图5 / Figure 5 制造业细分生产指数 / Manufacturing production indices（2024年，2015=100；同比 / year-on-year = 2024 change vs. 2023）", "HCP industrial production index, Le Maroc en chiffres 2025, printed p. 71.")
    para(doc, "细分制造业指数更能解释行业选择。汽车工业指数达到157.6，同比增长11.7%；化工指数154.8，同比增长13.8%；计算机、电子和光学产品指数125.2，同比增长24.5%。这支持将汽车链、电池材料、化工材料和电子件作为本章主线；其他制造业只作为背景变量处理。", 7)


def add_trade_section(doc):
    heading(doc, "5. 外贸结构与出口平台逻辑", 1)
    para(doc, "2024年摩洛哥进口7,612.7亿MAD、出口4,563.4亿MAD，货物贸易逆差约3,049.3亿MAD。进口侧的最大项目包括设备产品、消费品、半成品和能源；出口侧的最大项目包括消费品、半成品、设备产品和食品。对投资者而言，这说明摩洛哥有出口平台属性，但制造链条仍依赖进口设备、能源、塑料、化工品和部分电气件。", 8)
    add_figure(doc, ASSETS / "fig6_trade_structure.png", "按产品类型划分的进出口结构条形图")
    add_caption(doc, "图6 / Figure 6 按产品类型划分的进出口结构 / Imports and exports by product type（2024年，十亿MAD / bn MAD）", "Office des Changes, Le Maroc en chiffres 2025, printed p. 106.")
    rows = [(x, f"{v/1000:.1f}") for x, v in DATA["major_exports"]]
    add_table(doc, ["主要出口品\nMajor export item", "2024出口额（十亿MAD）\n2024 exports (bn MAD)"], rows, [5000, 2600], font_size=8.6)
    add_source(doc, "Office des Changes, Le Maroc en chiffres 2025, printed p. 108.")
    para(doc, "出口品结构与汽车链直接相关。2024年电线电缆出口477.3亿MAD、汽车零部件出口171.0亿MAD，肥料出口641.0亿MAD，说明摩洛哥已经形成汽车电气线束和磷化工出口基础。新能源项目不能简单等同于“新产业从零开始”，但电池材料、电解液和铜箔仍需要逐项核验本地供应商、进口原料、港口仓储和危化品许可。")
    add_figure(doc, ASSETS / "fig7_trade_partners_exports.png", "主要出口目的国份额条形图")
    add_caption(doc, "图7 / Figure 7 主要出口目的国份额 / Export destination shares（2024年，%）", "Office des Changes, Le Maroc en chiffres 2025, printed p. 112.")
    rows = [(c, f"{exp:.1f}%", f"{imp:.1f}%") for c, exp, imp in DATA["trade_partners"]]
    add_table(doc, ["国家\nCountry", "出口份额\nExport share", "进口份额\nImport share"], rows, [2800, 2200, 2200], font_size=8.5)
    add_source(doc, "Office des Changes, Le Maroc en chiffres 2025, printed pp. 112-113.")
    para(doc, "贸易伙伴结构决定市场进入的运营重点。西班牙和法国合计占2024年出口约41.2%；中国占进口11.9%，但出口目的地份额仅0.9%。对中国制造企业，这意味着摩洛哥基地更可能承担“从中国设备/部分材料输入、在摩洛哥加工、向欧洲客户交付”的角色。尽调应重点核验原产地规则、客户认证周期、海运班期、欧元结算和本地银行审查。")


def add_infrastructure_section(doc):
    heading(doc, "6. 基础设施、能源、水与物流约束", 1)
    para(doc, "选址不能只按园区优惠排序。2024年全国道路网络58,835公里，其中高速公路1,800公里；铁路货运2,142.1万吨；NAP管理港口吞吐9,990.8万吨，Tanger Med处理货物1.41亿吨；商业航空货运95,439吨。这些指标说明摩洛哥具备出口型制造的主干物流条件，但具体项目要区分集装箱、滚装、大宗散货、危化品和样件/备件空运。", 9)
    rows = DATA["logistics"]
    add_table(doc, ["变量\nVariable", "2024数据\n2024 data", "投资含义\nInvestment implication"], rows, [1900, 1700, 5760], font_size=8.2)
    add_source(doc, "Transport, port and airport tables in Le Maroc en chiffres 2025, printed pp. 86-94.")
    para(doc, "Jorf Lasfar和Tanger服务的项目逻辑不同。Jorf Lasfar在港口数据中是重要进口和出口节点，适合磷化工、化工原料、大宗能源和电解液等重化工相关布局；Tanger Med则服务汽车、零部件、集装箱和面向欧洲的滚动交付。若项目同时依赖中国进口设备、欧洲客户交付和本地化供应商，应把港口类型和陆运距离作为财务模型变量。")
    para(doc, "磷化工应按上下游拆开判断。上游磷矿采选和基础磷酸盐资源不能按一般制造业项目假设可进入；本章只能从出口结构确认肥料、磷酸和相关化工品已经构成摩洛哥外贸的重要组成部分。对外资项目更可操作的核验方向，是磷酸、肥料副产品、氟硅酸盐、净化磷酸、前驱体相关化学品、包装材料、环保处理和港口仓储等中下游环节。行业篇需要单独核验资源准入、OCP或其关联供应安排、危化品许可、尾气/废水处理、港口危化仓储和长期供料合同。", 8)
    add_figure(doc, ASSETS / "fig8_energy.png", "一次能源消费结构横向条形图")
    add_caption(doc, "图8 / Figure 8 一次能源消费结构 / Primary energy consumption mix（2024年，千吨油当量 / ktoe）", "Ministry of Energy Transition and Sustainable Development; ONEE, Le Maroc en chiffres 2025, printed p. 67.")
    para(doc, "能源结构是高耗能项目的硬约束。2024年所需净电能为45,698百万kWh，其中热电31,961百万kWh、风电9,078百万kWh、太阳能1,645百万kWh；一次能源消费中石油产品和煤仍占大头。电池材料、铜材、电解液和轮胎项目应在投资协议前核验电力接入容量、峰谷电价、备用电源、水资源、污水处理、危化品仓储和碳足迹要求。", 10)


def add_region_profile_section(doc):
    heading(doc, "7. 区域/选址底图与区域画像", 1)
    para(doc, "区域判断不能从行政区名字直接推出投资结论。行政图只解决“项目在哪个区域”的参照问题；选址判断必须回到港口类型、陆运距离、劳动力池、能源/水、EHS许可和客户交付要求。下表用于后续行业报告复用：行业篇应在对应区域行下补充园区报价、接电容量、取排水文件、客户审厂时间和供应商名单。")
    rows = [
        ("丹吉尔-得土安-胡塞马\nTanger-Tetouan-Al Hoceima", "Tanger Med；Tanger/Tanger Tech", "汽车链、轮胎、铜材、零部件、出口包装", "若依赖倒班和技工，核验Tanger周边培训与通勤半径", "核验自由区条件、消防、工业用电、危化品仓储边界", "汽车零部件、轮胎、铜材、轻量化材料", "船期、客户审厂、自由区规则、园区接电函"),
        ("卡萨布兰卡-塞塔特\nCasablanca-Settat", "Casablanca港；全国商务服务中心", "总部、供应商管理、消费品和工业服务", "管理、财务、商务岗位供给强；制造用地成本需单列", "核验城市周边工业用地、通勤、环保容量", "区域总部、售后、轻制造、进口分拨", "租金/用地、服务商清单、进口清关周期"),
        ("拉巴特-萨累-盖尼特拉\nRabat-Sale-Kenitra", "Rabat/Kenitra走廊；汽车制造节点", "汽车链、电池项目协调、政府接口", "适合技术/行政和汽车链岗位；普工需按园区半径测算", "核验客户认证、园区许可、电力接入", "电池、汽车电子、线束、底盘件", "客户名单、园区条件、用工成本、许可清单"),
        ("非斯-梅克内斯\nFes-Meknes", "内陆城市群；连接北部和中部市场", "劳动力池、内陆配套、成本备选", "城市失业率较高；不能直接等同熟练工可得", "核验陆运到港成本、培训、用水和排放", "劳动密集零部件、包装、内陆供应商", "工资、培训机构、陆运报价、排污容量"),
        ("马拉喀什-萨菲\nMarrakech-Safi", "Safi/Jorf Lasfar关联通道；内陆服务节点", "部分工业和服务支撑；旅游服务挤占劳动力季节性", "核验旺季劳动力竞争和住宿通勤", "核验水资源、排污、至港口距离", "非核心制造、服务支持、部分材料项目", "水源文件、陆运周期、季节性用工数据"),
        ("苏斯-马萨\nSouss-Massa", "Agadir港；南部产业和农产品通道", "食品、包装、部分面向南部市场物流", "劳动力池较区域化；高技能岗位需外部补充", "核验水资源和长距离出口物流", "包装、农食供应链、南部服务节点", "港口班期、水资源、到客户运输成本"),
        ("东部大区\nL'Oriental", "Nador/东部通道；靠近地中海东段", "成本备选、东部市场和潜在物流节点", "城市失业率高；需区分招聘窗口和技能缺口", "核验港口可用性、陆运距离、电力和园区成熟度", "成本敏感环节、区域分拨、轻制造", "园区成熟度、港口方案、培训资源"),
        ("贝尼迈拉勒-海尼夫拉\nBeni Mellal-Khenifra", "内陆中部；连接Casablanca和内陆市场", "内陆成本备选、部分原料/农业关联", "城市失业率较高；管理和工程岗位需外部调配", "核验水、电、环保和到港陆运", "包装、一般制造、内陆仓配", "陆运报价、水电接入、EHS许可路径"),
        ("德拉-塔菲拉勒特\nDraa-Tafilalet", "东南内陆；远离主要出口港", "不宜默认作为出口制造首选", "劳动力需按具体城市核验；外派比例可能上升", "水资源和物流时间是前置约束", "资源/能源相关前期研究、区域服务", "水权、道路时间、施工条件、政府接口"),
        ("南部地区\nSouth regions", "Guelmim、Laayoune、Dakhla等南部节点", "大西洋南向物流和特定政策项目", "HCP失业数据合并呈现；不能拆分到单一区域", "核验水、电、港口、土地和政策文件", "南向物流、特定资源/能源项目", "分区域数据、港口计划、水电文件、政策依据"),
    ]
    add_table(
        doc,
        ["区域\nRegion", "主要入口/物流节点\nGateway", "产业适配\nIndustrial fit", "劳动力含义\nLabor implication", "能源/水/EHS核验点\nEnergy-water-EHS", "适合优先核验的行业\nSectors to test", "行业篇需补充证据\nEvidence to add"],
        rows,
        [1220, 1300, 1320, 1350, 1450, 1360, 1360],
        font_size=5.9,
    )
    add_source(doc, "区域名称参照ARM官方行政区划底图；物流、能源和人口变量来自本章CSV数据底稿及Le Maroc en chiffres 2025。")


def add_projects_section(doc):
    heading(doc, "8. 新能源/汽车链项目落地背景", 1)
    para(doc, "中企项目清单显示，摩洛哥正在吸引围绕电池材料、轮胎、汽车零部件、铜材和电解液形成的供应链组合。这个组合对投资判断的含义是：产业集聚正在形成，但供应链完整度仍未自动成立。每个拟进入企业都要核验自己的上游原料、关键设备、下游客户和副产物处理是否能在摩洛哥闭环；“已有项目很多”只能作为产业集聚信号，不能替代项目级尽调。", 11)
    rows = [(company, segment, location, content) for company, segment, location, content, _evidence in DATA["projects"]]
    add_table(doc, ["企业/项目\nCompany/project", "环节\nSegment", "地点\nLocation", "产能/投资或业务内容\nCapacity/investment/business"], rows, [2350, 1600, 1750, 3660], font_size=7.2)
    add_source(doc, "本项目 research/morocco_country_macro_background/notes/morocco-chinese-investment-company-map.md；正文仅保留已由公告或项目材料核验的核心项目。")
    para(doc, "项目分布提示两个进入路径。第一类是Tanger/Tanger Tech路径，服务汽车链、轮胎、铜材和零部件，重点变量是欧洲交付、自由区、劳动力和汽车客户认证。第二类是Jorf Lasfar路径，服务电池材料、电解液和化工原料，重点变量是港口大宗物流、电力、水、危化品许可和环境合规。COBCO只应作为新能源材料生态中的一个项目节点，不应把Al Mada写成本章主线。")


def add_action_section(doc):
    heading(doc, "9. 对投资者的行动含义", 1)
    para(doc, "本章数据导向的结论是：进入决策必须拆成可核验变量。对中国新能源和汽车链企业，关键问题是项目的客户、产能、能耗、物流、原料和现金流能否在摩洛哥形成可执行闭环。后续行业篇引用本章统计数字时，应回到CSV底稿的dataset_id、指标、年份和来源页码。")
    rows = [
        ("选址 / Site selection", "项目产品依赖欧洲客户交付或大宗化工原料", "Tanger更适合集装箱/汽车链，Jorf Lasfar更适合化工和大宗港口逻辑", "港口类型、陆运距离、自由区条件、客户认证、仓储与清关周期"),
        ("用工 / Labor", "岗位涉及倒班、EHS、设备维护、质量体系", "总体失业率不能等同于熟练工供给；需提前建设培训和外派梯队", "岗位清单、当地培训机构、工资等级、外籍员工签证、语言要求"),
        ("能源/水 / Energy-water", "电解液、铜材、电池材料、轮胎等高能耗或高用水项目", "电力容量、水源、污水和排放许可将影响开工和满产时间", "接入容量、备用电源、用水指标、排污许可、消防/危化品审批"),
        ("外汇与回款 / FX-remittance", "采购、融资、销售和母公司考核币种不一致", "利润确认、分配、换汇、银行审查和汇出存在时间差", "合同币种、对冲政策、银行文件清单、分红流程、集团内部贷款安排"),
        ("供应链本地化 / Localization", "客户要求本地/区域供应、原产地或碳足迹要求", "进口设备和原料依赖会削弱本地化收益，需要逐项替代计划", "BOM拆解、本地供应商清单、原产地规则、客户审厂、关键原料进口路径"),
    ]
    add_table(doc, ["行动项\nAction", "触发条件\nTrigger", "实务后果\nPractical consequence", "尽调问题\nDue diligence question"], rows, [1250, 2300, 2850, 2960], font_size=7.7)
    add_source(doc, "作者根据本章数据、项目矩阵和市场进入变量整理。")
    add_callout(doc, "行业篇延伸规则", [
        "欧盟客户导向项目：核验原产地、客户认证、港口交付和欧元回款周期，满足这些条件时才可把摩洛哥定位为出口制造平台。",
        "劳动密集型项目：普工和操作工供给可作为招聘窗口；化工、电气、质量体系和EHS岗位应单独评估熟练工供给、培训周期和外派比例。",
        "多币种项目：采购、销售、融资、纳税账簿和母公司回报币种不一致时，应把换汇、银行审查、分红批准和回款时间差列入敏感性分析。",
    ])


def add_sources_section(doc):
    doc.add_page_break()
    heading(doc, "脚注", 1)
    for i, note in enumerate(SOURCE_NOTES, start=1):
        p = doc.add_paragraph()
        set_para_style(p, after=3, line=1.0)
        r = p.add_run(f"[{i}] ")
        set_run_font(r, size=8.5, bold=True, color=DARK_BLUE)
        r2 = p.add_run(note)
        set_run_font(r2, size=8.5, color="111827")


def apply_word_footnotes(docx_path: Path, notes: list[str]):
    from lxml import etree

    ns = {
        "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
        "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    }
    w_ns = ns["w"]

    tmp_path = docx_path.with_suffix(".footnotes.tmp.docx")
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        document_xml = etree.fromstring(zin.read("word/document.xml"))
        rels_xml = etree.fromstring(zin.read("word/_rels/document.xml.rels"))
        types_xml = etree.fromstring(zin.read("[Content_Types].xml"))

        for run in document_xml.xpath(".//w:r", namespaces=ns):
            texts = run.xpath("./w:t", namespaces=ns)
            if len(texts) != 1:
                continue
            marker = texts[0].text or ""
            match = re.fullmatch(r"\[(\d+)\]", marker)
            if not match:
                continue
            note_id = int(match.group(1))
            if note_id < 1 or note_id > len(notes):
                continue
            rpr = run.find(f"{{{w_ns}}}rPr")
            for child in list(run):
                if child is not rpr:
                    run.remove(child)
            t_open = etree.Element(f"{{{w_ns}}}t")
            t_open.text = "["
            ref = etree.Element(f"{{{w_ns}}}footnoteReference")
            ref.set(f"{{{w_ns}}}id", str(note_id))
            t_close = etree.Element(f"{{{w_ns}}}t")
            t_close.text = "]"
            run.append(t_open)
            run.append(ref)
            run.append(t_close)

        footnotes = etree.Element(f"{{{w_ns}}}footnotes", nsmap={"w": w_ns})
        for fid, child_name in [("-1", "separator"), ("0", "continuationSeparator")]:
            footnote = etree.SubElement(footnotes, f"{{{w_ns}}}footnote")
            footnote.set(f"{{{w_ns}}}id", fid)
            footnote.set(f"{{{w_ns}}}type", child_name)
            p = etree.SubElement(footnote, f"{{{w_ns}}}p")
            r = etree.SubElement(p, f"{{{w_ns}}}r")
            etree.SubElement(r, f"{{{w_ns}}}{child_name}")
        for note_id, note in enumerate(notes, start=1):
            footnote = etree.SubElement(footnotes, f"{{{w_ns}}}footnote")
            footnote.set(f"{{{w_ns}}}id", str(note_id))
            p = etree.SubElement(footnote, f"{{{w_ns}}}p")
            ppr = etree.SubElement(p, f"{{{w_ns}}}pPr")
            pstyle = etree.SubElement(ppr, f"{{{w_ns}}}pStyle")
            pstyle.set(f"{{{w_ns}}}val", "FootnoteText")
            r1 = etree.SubElement(p, f"{{{w_ns}}}r")
            rpr = etree.SubElement(r1, f"{{{w_ns}}}rPr")
            rstyle = etree.SubElement(rpr, f"{{{w_ns}}}rStyle")
            rstyle.set(f"{{{w_ns}}}val", "FootnoteReference")
            t1 = etree.SubElement(r1, f"{{{w_ns}}}t")
            t1.text = f"[{note_id}] "
            r2 = etree.SubElement(p, f"{{{w_ns}}}r")
            t2 = etree.SubElement(r2, f"{{{w_ns}}}t")
            t2.text = note

        existing_rels = rels_xml.xpath(
            "./rel:Relationship[@Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes']",
            namespaces=ns,
        )
        if not existing_rels:
            used_ids = {rel.get("Id") for rel in rels_xml.xpath("./rel:Relationship", namespaces=ns)}
            rid_num = 1
            while f"rId{rid_num}" in used_ids:
                rid_num += 1
            rel = etree.SubElement(rels_xml, f"{{{ns['rel']}}}Relationship")
            rel.set("Id", f"rId{rid_num}")
            rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes")
            rel.set("Target", "footnotes.xml")

        existing_types = types_xml.xpath("./ct:Override[@PartName='/word/footnotes.xml']", namespaces=ns)
        if not existing_types:
            override = etree.SubElement(types_xml, f"{{{ns['ct']}}}Override")
            override.set("PartName", "/word/footnotes.xml")
            override.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml")

        for item in zin.infolist():
            if item.filename in {"word/document.xml", "word/_rels/document.xml.rels", "[Content_Types].xml", "word/footnotes.xml"}:
                continue
            zout.writestr(item, zin.read(item.filename))
        zout.writestr("word/document.xml", etree.tostring(document_xml, xml_declaration=True, encoding="UTF-8", standalone="yes"))
        zout.writestr("word/_rels/document.xml.rels", etree.tostring(rels_xml, xml_declaration=True, encoding="UTF-8", standalone="yes"))
        zout.writestr("[Content_Types].xml", etree.tostring(types_xml, xml_declaration=True, encoding="UTF-8", standalone="yes"))
        zout.writestr("word/footnotes.xml", etree.tostring(footnotes, xml_declaration=True, encoding="UTF-8", standalone="yes"))
    tmp_path.replace(docx_path)


def build_doc():
    build_assets()
    doc = Document()
    configure_doc(doc)
    add_title_block(doc)
    add_portfolio_usage_section(doc)
    add_dashboard(doc)
    add_population_section(doc)
    add_macro_section(doc)
    add_industry_section(doc)
    add_trade_section(doc)
    add_infrastructure_section(doc)
    add_region_profile_section(doc)
    add_projects_section(doc)
    add_action_section(doc)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT)
    apply_word_footnotes(OUT, SOURCE_NOTES)
    return OUT


if __name__ == "__main__":
    out = build_doc()
    print(out)
