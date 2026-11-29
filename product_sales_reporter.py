from __future__ import annotations

import io
import math
import posixpath
import re
import tempfile
import threading
import traceback
import zipfile
from collections import OrderedDict
from copy import copy
from dataclasses import dataclass, field, replace
from datetime import datetime
from pathlib import Path
from typing import Callable, Iterable, Mapping
from xml.etree import ElementTree as ET

import openpyxl
import xlrd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage
from PIL import ImageOps
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas


ProgressCallback = Callable[[str], None]

REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
MAIN_DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

APPLE_TEXT = "1F1F1F"
APPLE_MUTED = "6E6E73"
APPLE_LINE = "E8E8ED"
APPLE_SOFT = "F5F5F7"
APPLE_BLUE = "0066CC"
APPLE_PURPLE = "AF52DE"
APPLE_GREEN = "34C759"
APPLE_PINK = "FF2D55"
CUSTOM_TAG_DARK_RED = "8B1A1A"
SALES_CHANGE_RED = "8B1A1A"
SALES_CHANGE_GREEN = "1F6F43"
SALES_COMPARISON_HEADERS = {"销售变化", "变化率"}
ZERO_OR_NEGATIVE_SHEET_TITLE = "销售=0或<0"
ZERO_OR_NEGATIVE_SKC_TITLE = "销售=0 或 销售<0 商品SKC清单"
APP_VERSION = "2026-09-23-column-mapping-v1"
STORE_ALIASES = {"C87C": "C878", "C848": "C638"}
EXCLUDED_STORES = {"C00A", "C00B", "C00C", "C0T4", "C08A"}
WAREHOUSE_CODE = "总库"
FRAGRANCE_WAREHOUSE_CODE = "香水仓"
OTHER_INSTITUTION_CODES = ("C00A", "C00B", "C00C", "C0T4", "C08A")
OTHER_INSTITUTION_LABEL = "其他机构"
PDF_FONT_NAME = "MicrosoftYaHei"
PDF_FALLBACK_FONT_NAME = "STSong-Light"
PDF_FONT_CANDIDATES = (
    "/Applications/Microsoft Word.app/Contents/Resources/DFonts/msyh.ttf",
    "/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts/msyh.ttf",
    "/Applications/Microsoft Excel.app/Contents/Resources/DFonts/msyh.ttc",
    "/Library/Fonts/Microsoft YaHei.ttf",
    "/Library/Fonts/msyh.ttf",
    "~/Library/Fonts/Microsoft YaHei.ttf",
    "~/Library/Fonts/msyh.ttf",
)
PDF_PRODUCT_CARDS_PER_PAGE = 12
_ACTIVE_PDF_FONT_NAME: str | None = None
EXPORT_SCOPE_NATIONAL = "national"
EXPORT_SCOPE_REGION = "region"
EXPORT_SCOPE_STORE = "store"
EXPORT_SCOPE_LABELS = {
    EXPORT_SCOPE_NATIONAL: "仅导出全国报告",
    EXPORT_SCOPE_REGION: "仅导出各区域报告",
    EXPORT_SCOPE_STORE: "各区域细分到各门店报告",
}
AGGREGATION_SKC = "skc"
AGGREGATION_STYLE_COLOR = "style_color"
AGGREGATION_STYLE_COLOR_MULTI_SEASON = "style_color_multi_season"
AGGREGATION_MODE_LABELS = {
    AGGREGATION_SKC: "按SKC汇总",
    AGGREGATION_STYLE_COLOR: "按款号+颜色汇总",
    AGGREGATION_STYLE_COLOR_MULTI_SEASON: "按款号+颜色汇总（仅显示同款色，出现多季节）",
}
FOCUS_SECTION_LOGIC = {
    "高库存高销售商品": "计算逻辑：库存>0且销售>0，按销售降序、库存降序、累销数量降序取前N款（默认20）。",
    "高库存低销售商品": "计算逻辑：库存>0，优先销售=0，按库存降序、销售升序取前N款（默认20）。",
}
STORE_SKC_COUNT_NOTE = "计算逻辑：总SKC=本周期全部SKC；已售SKC/未售SKC按款号+颜色唯一值；退货SKC销量<0，因此已售SKC+未售SKC可能小于总SKC。"
NATIONAL_SKC_COUNT_NOTE = "计算逻辑：总SKC=本周期出现的全部SKC；已售SKC=销量>0且门店库存>0的款号+颜色唯一值；售罄SKC=销量>0且门店库存=0的款号+颜色唯一值；未售SKC=销量=0的款号+颜色唯一值；发生退货SKC在此区间销量<0，因此已售SKC+售罄SKC+未售SKC可能小于总SKC。"
AVERAGE_DISCOUNT_NOTE = "平均折扣计算逻辑：平均折扣=ALL文件按库存×吊牌价加权后的D列平均值，等同于库存折后价总值/吊牌价总值换算后的折扣值；D=100不计入，若全部为100则按100显示。"
HIDE_FIELD_STORE_INVENTORY = "store_inventory"
HIDE_FIELD_WAREHOUSE_INVENTORY = "warehouse_inventory"
HIDE_FIELD_TOTAL_SALES = "total_sales"
HIDE_FIELD_HISTORICAL_SALES = "historical_sales"
HIDE_FIELD_LABELS = OrderedDict(
    [
        (HIDE_FIELD_STORE_INVENTORY, "隐藏门店库存"),
        (HIDE_FIELD_WAREHOUSE_INVENTORY, "隐藏总库库存"),
        (HIDE_FIELD_TOTAL_SALES, "隐藏总销售"),
        (HIDE_FIELD_HISTORICAL_SALES, "隐藏历史累计销量"),
    ]
)

# Source workbook column indexes are zero-based.
SALES_DISCOUNT_COL = 5  # F: 基础折扣
SALES_PRICE_COL = 6  # G: 基础价格
ALL_DISCOUNT_COL = 3  # D: 基础折扣
ALL_PRICE_COL = 4  # E: 基础价格


@dataclass(frozen=True)
class ImageAsset:
    skc: str
    path: Path
    width: int
    height: int


@dataclass(frozen=True)
class AllProductMetric:
    discount: float
    historical_cumulative_sales: float
    group: str = ""
    season: str = ""
    inventory: float = 0.0
    sales: float = 0.0
    price: float = 0.0
    category: str = ""


@dataclass(frozen=True)
class SeasonMetricItem:
    product_key: str
    season: str
    inventory: float
    sales: float
    discount: float
    price: float = 0.0
    previous_sales: float = 0.0
    historical_cumulative_sales: float = 0.0
    historical_key: str = ""


@dataclass(frozen=True)
class ProductCardTag:
    label: str
    color: str


@dataclass(frozen=True)
class ProductCardTextRun:
    text: str
    hidden: bool = False
    color: str | None = None


@dataclass(frozen=True)
class ProductRecord:
    skc: str
    store: str
    region: str
    price: float
    discount: float
    season: str
    category: str
    inventory: float
    sales: float
    sell_through: float
    actual_inventory: float
    cumulative_sales: float
    purchase_sales_rate: float
    size_inventory: tuple[tuple[str, float], ...] = ()
    historical_cumulative_sales: float = 0.0
    included_skc: tuple[str, ...] = ()
    season_codes: tuple[str, ...] = ()
    discount_label: str = ""
    kids_size_inventory: tuple[tuple[str, float], ...] = ()
    is_kids: bool = False
    metric_season: str = ""
    season_metrics: tuple[SeasonMetricItem, ...] = ()
    is_ip: bool = False
    is_dellalo: bool = False
    custom_tag_label: str = ""
    warehouse_inventory: float = 0.0
    other_inventory: float = 0.0
    previous_sales: float = 0.0


@dataclass(frozen=True)
class SeasonSummaryRow:
    label: str
    skc_count: int
    inventory: float
    sales: float
    discount: float
    sell_through: float
    historical_cumulative_sales: float = 0.0
    historical_sell_through: float = 0.0
    previous_sales: float = 0.0
    is_total: bool = False


@dataclass(frozen=True)
class SeasonSummary:
    detail_rows: list[SeasonSummaryRow]
    segment_rows: list[SeasonSummaryRow]
    all_total: SeasonSummaryRow
    season_from: str = ""
    season_to: str = ""
    season_ranges: tuple["SeasonRangeSpec", ...] = ()


SeasonRangeSpec = tuple[str, str, str]


@dataclass(frozen=True)
class StoreReport:
    store: str
    region: str
    period: str
    records: list[ProductRecord]
    kpis: OrderedDict[str, float]
    high_inventory_high_sales: list[ProductRecord]
    high_inventory_low_sales: list[ProductRecord]
    all_sold_products: list[ProductRecord]
    all_unsold_products: list[ProductRecord]
    return_products: list[ProductRecord]
    previous_period: str = ""
    previous_kpis: OrderedDict[str, float] = field(default_factory=OrderedDict)


@dataclass(frozen=True)
class NationalReport:
    period: str
    store_reports: list[StoreReport]
    kpis: OrderedDict[str, float]
    all_products: list[ProductRecord]
    sold_products: list[ProductRecord]
    unsold_products: list[ProductRecord]
    return_products: list[ProductRecord]
    sold_out_products: list[ProductRecord]
    store_inventory: float = 0.0
    fragrance_warehouse_inventory: float = 0.0
    warehouse_inventory: float = 0.0
    other_institution_inventory: float = 0.0
    other_institution_codes: tuple[str, ...] = ()
    season_summary: SeasonSummary | None = None
    previous_period: str = ""
    previous_kpis: OrderedDict[str, float] = field(default_factory=OrderedDict)

    @property
    def store_count(self) -> int:
        return len(self.store_reports)


@dataclass(frozen=True)
class ReportResult:
    workbook_path: Path | None
    pdf_paths: list[Path]
    store_count: int
    period: str
    region_workbook_paths: list[Path]
    national_workbook_path: Path | None = None
    national_pdf_path: Path | None = None


def parse_sales_period(path: str | Path) -> str:
    """Return the filename date token, such as 0601-0605."""
    match = re.search(r"(\d{4}-\d{4})", Path(path).stem)
    return match.group(1) if match else "未标注期间"


def _period_comparison_text(period: str, previous_period: str | None = None) -> str:
    if _has_previous_period(previous_period):
        return f"期间 {period}  |  对比上周期 {previous_period}"
    return f"期间 {period}"


def _reports_previous_period(reports: Iterable[StoreReport]) -> str:
    for report in reports:
        if _has_previous_period(report.previous_period):
            return report.previous_period
    return ""


def skc_image_key(skc: str) -> str:
    """Return style-color key from SKC positions 2-9 and 11-13."""
    value = str(skc).strip()
    if len(value) < 13:
        return value
    return f"{value[1:9]}{value[10:13]}"


def _unique_style_color_count(records: Iterable["ProductRecord"]) -> int:
    return len(
        {
            skc_image_key(record.skc)
            for record in records
            if str(record.skc).strip()
        }
    )


def skc_season_code(skc: str) -> str:
    value = str(skc).strip()
    return value[13:15] if len(value) >= 15 else ""


def skc_defect_level(skc: str) -> str:
    value = str(skc).strip()
    return value[15:16] if len(value) >= 16 else ""


def is_defect_skc(skc: str) -> bool:
    return bool(skc_defect_level(skc))


def build_store_report(
    store: str, records: list[ProductRecord], period: str, top_n: int = 20
) -> StoreReport:
    region = next((record.region for record in records if record.region), "")
    total_inventory = sum(record.inventory for record in records)
    total_sales = sum(record.sales for record in records)
    total_cumulative_sales = sum(record.cumulative_sales for record in records)
    sell_through = _safe_percent(total_sales, total_sales + total_inventory)
    avg_discount = _weighted_average_discount_from_records(records)
    all_sold = [record for record in records if record.sales > 0]
    all_sold.sort(key=lambda record: (-record.sales, -record.inventory, record.skc))
    all_unsold = [record for record in records if record.sales == 0]
    all_unsold.sort(key=lambda record: (-record.inventory, record.skc))
    return_products = [record for record in records if record.sales < 0]
    return_products.sort(key=lambda record: (record.sales, -record.inventory, record.skc))

    kpis: OrderedDict[str, float] = OrderedDict(
        [
            ("SKC数", len({record.skc for record in records})),
            ("库存", total_inventory),
            ("销售", total_sales),
            ("售罄率", sell_through),
            ("累销数量", total_cumulative_sales),
            ("平均折扣", avg_discount),
            ("已售SKC", _unique_style_color_count(all_sold)),
            ("未售SKC", _unique_style_color_count(all_unsold)),
        ]
    )

    high_sales = [
        record
        for record in records
        if record.inventory > 0 and record.sales > 0
    ]
    high_sales.sort(
        key=lambda record: (
            -record.sales,
            -record.inventory,
            -record.cumulative_sales,
            record.skc,
        )
    )

    low_sales = [record for record in records if record.inventory > 0]
    low_sales.sort(
        key=lambda record: (
            0 if record.sales == 0 else 1,
            -record.inventory,
            record.sales,
            record.skc,
        )
    )

    return StoreReport(
        store=store,
        region=region,
        period=period,
        records=records,
        kpis=kpis,
        high_inventory_high_sales=high_sales[:top_n],
        high_inventory_low_sales=low_sales[:top_n],
        all_sold_products=all_sold,
        all_unsold_products=all_unsold,
        return_products=return_products,
    )


def extract_skc_images(
    skc_file: str | Path,
    cache_dir: str | Path,
    wanted_skc: set[str] | None = None,
    image_sources: Mapping[str, Iterable[str]] | None = None,
) -> dict[str, ImageAsset]:
    """Extract embedded SKC pictures by row anchor and return thumbnail assets."""
    skc_path = Path(skc_file)
    cache_path = Path(cache_dir)
    cache_path.mkdir(parents=True, exist_ok=True)

    row_to_skc = _read_skc_rows(skc_path)
    wanted_values = set(wanted_skc) if wanted_skc is not None else None
    wanted_by_source: dict[str, list[str]] = {}
    if image_sources:
        if wanted_values is None:
            wanted_values = set()
        for target, sources in image_sources.items():
            target_skc = str(target).strip()
            if not target_skc:
                continue
            wanted_values.add(target_skc)
            for source in sources:
                source_skc = str(source).strip()
                if source_skc:
                    wanted_by_source.setdefault(source_skc, []).append(target_skc)

    wanted_by_key: dict[str, list[str]] = {}
    if wanted_values is not None:
        for skc in sorted(wanted_values):
            wanted_by_key.setdefault(skc_image_key(skc), []).append(skc)
    selected_media: dict[str, tuple[str, int, int]] = {}

    with zipfile.ZipFile(skc_path) as archive:
        first_sheet_path = _first_sheet_xml_path(archive)
        sheet_rels_path = _relationship_path_for_xml(first_sheet_path)
        sheet_rels = _read_relationships(archive, sheet_rels_path)

        drawing_paths = [
            _resolve_relationship_target(first_sheet_path, target)
            for rel_id, (target, rel_type) in sheet_rels.items()
            if rel_type.endswith("/drawing")
        ]

        drawing_order = 0
        for drawing_path in drawing_paths:
            drawing_rels = _read_relationships(
                archive, _relationship_path_for_xml(drawing_path)
            )
            root = ET.fromstring(archive.read(drawing_path))
            for anchor in list(root):
                drawing_order += 1
                blip = anchor.find(
                    f".//{{{MAIN_DRAWING_NS}}}blip"
                )
                from_row = anchor.find(
                    f".//{{{DRAWING_NS}}}from/{{{DRAWING_NS}}}row"
                )
                if blip is None or from_row is None:
                    continue

                row_number = int(from_row.text or "0") + 1
                skc = row_to_skc.get(row_number)
                if not skc:
                    continue
                target_skc = _image_targets_for_skc(
                    skc,
                    wanted_values,
                    wanted_by_key,
                    wanted_by_source,
                )
                if not target_skc:
                    continue

                rel_id = blip.attrib.get(f"{{{OFFICE_REL_NS}}}embed")
                if not rel_id or rel_id not in drawing_rels:
                    continue

                media_target, _ = drawing_rels[rel_id]
                media_path = _resolve_relationship_target(drawing_path, media_target)
                if media_path not in archive.namelist():
                    continue

                for target, priority in target_skc:
                    current = selected_media.get(target)
                    if current is None or (priority, drawing_order) >= (current[1], current[2]):
                        selected_media[target] = (media_path, priority, drawing_order)

        assets: dict[str, ImageAsset] = {}
        media_cache: dict[str, ImageAsset] = {}
        for skc, (media_path, _, _) in selected_media.items():
            asset = media_cache.get(media_path)
            if asset is None:
                asset = _write_thumbnail(skc, archive.read(media_path), cache_path)
                if asset:
                    media_cache[media_path] = asset
            if asset:
                assets[skc] = ImageAsset(
                    skc=skc,
                    path=asset.path,
                    width=asset.width,
                    height=asset.height,
                )
        return assets


def read_sales_records(
    sales_file: str | Path, include_warehouse: bool = False
) -> list[ProductRecord]:
    workbook = xlrd.open_workbook(str(sales_file), on_demand=True)
    sheet = workbook.sheet_by_index(0)
    size_headers = _read_size_headers(sheet)
    kids_size_headers = _read_kids_size_headers(sheet)
    records: list[ProductRecord] = []

    for row_index in range(7, sheet.nrows):
        product_value = sheet.cell_value(row_index, 0)
        store = str(sheet.cell_value(row_index, 1)).strip()
        if not store or _is_excluded_store(store) or (store == WAREHOUSE_CODE and not include_warehouse):
            continue
        if not isinstance(product_value, str):
            continue

        skc = product_value.strip()
        if not skc or not any(char.isalpha() for char in skc):
            continue

        records.append(
            ProductRecord(
                skc=skc,
                store=store,
                region=str(sheet.cell_value(row_index, 2)).strip(),
                price=_to_float(sheet.cell_value(row_index, SALES_PRICE_COL)),
                discount=_to_float(sheet.cell_value(row_index, SALES_DISCOUNT_COL)),
                season=str(sheet.cell_value(row_index, 12)).strip(),
                category=str(sheet.cell_value(row_index, 13)).strip(),
                inventory=_to_float(sheet.cell_value(row_index, 14)),
                sales=_to_float(sheet.cell_value(row_index, 15)),
                sell_through=_to_float(sheet.cell_value(row_index, 16)),
                actual_inventory=_to_float(sheet.cell_value(row_index, 17)),
                cumulative_sales=_to_float(sheet.cell_value(row_index, 18)),
                purchase_sales_rate=_to_float(sheet.cell_value(row_index, 19)),
                size_inventory=_read_size_inventory(sheet, row_index, size_headers),
                kids_size_inventory=_read_size_inventory(sheet, row_index, kids_size_headers),
            )
        )

    return records


def read_other_institution_sales_records(sales_file: str | Path) -> list[ProductRecord]:
    workbook = xlrd.open_workbook(str(sales_file), on_demand=True)
    sheet = workbook.sheet_by_index(0)
    records: list[ProductRecord] = []

    for row_index in range(7, sheet.nrows):
        product_value = sheet.cell_value(row_index, 0)
        store = str(sheet.cell_value(row_index, 1)).strip()
        if store not in OTHER_INSTITUTION_CODES or not isinstance(product_value, str):
            continue

        skc = product_value.strip()
        if not skc or not any(char.isalpha() for char in skc):
            continue

        sales = _to_float(sheet.cell_value(row_index, 15))
        if sales == 0:
            continue

        records.append(
            ProductRecord(
                skc=skc,
                store=OTHER_INSTITUTION_LABEL,
                region=OTHER_INSTITUTION_LABEL,
                price=_to_float(sheet.cell_value(row_index, SALES_PRICE_COL)),
                discount=_to_float(sheet.cell_value(row_index, SALES_DISCOUNT_COL)),
                season=str(sheet.cell_value(row_index, 12)).strip(),
                category=str(sheet.cell_value(row_index, 13)).strip(),
                inventory=0.0,
                sales=sales,
                sell_through=_to_float(sheet.cell_value(row_index, 16)),
                actual_inventory=0.0,
                cumulative_sales=_to_float(sheet.cell_value(row_index, 18)),
                purchase_sales_rate=_to_float(sheet.cell_value(row_index, 19)),
            )
        )

    return records


def read_store_options(sales_file: str | Path) -> list[str]:
    records = read_sales_records(sales_file, include_warehouse=False)
    stores: OrderedDict[str, None] = OrderedDict()
    for record in records:
        store = _canonical_store(record.store)
        if store and not _is_excluded_store(store):
            stores.setdefault(store, None)
    return list(stores)


def read_all_product_metrics(all_sales_file: str | Path) -> dict[str, AllProductMetric]:
    """Read ALL metrics: D discount, E price, I group, K season, M inventory, N sales, Q cumulative sales."""
    workbook = xlrd.open_workbook(str(all_sales_file), on_demand=True)
    sheet = workbook.sheet_by_index(0)
    header_row = _find_header_row(sheet, "产品编号")
    start_row = header_row + 1 if header_row is not None else 6
    price_col = ALL_PRICE_COL
    discount_col = ALL_DISCOUNT_COL
    group_col = 8
    season_col = 10
    category_col = 11
    inventory_col = 12
    sales_col = 13
    q_col = 16

    metrics: dict[str, AllProductMetric] = {}
    for row_index in range(start_row, sheet.nrows):
        product_value = sheet.cell_value(row_index, 0)
        if not isinstance(product_value, str):
            continue
        skc = product_value.strip()
        if not skc or skc == "产品编号":
            continue
        existing = metrics.get(skc)
        metrics[skc] = AllProductMetric(
            discount=_to_float(sheet.cell_value(row_index, discount_col)),
            historical_cumulative_sales=(
                existing.historical_cumulative_sales if existing else 0.0
            )
            + _to_float(sheet.cell_value(row_index, q_col)),
            group=str(sheet.cell_value(row_index, group_col)).strip(),
            season=str(sheet.cell_value(row_index, season_col)).strip(),
            inventory=(existing.inventory if existing else 0.0)
            + _to_float(sheet.cell_value(row_index, inventory_col)),
            sales=(existing.sales if existing else 0.0)
            + _to_float(sheet.cell_value(row_index, sales_col)),
            price=_to_float(sheet.cell_value(row_index, price_col)),
            category=str(sheet.cell_value(row_index, category_col)).strip(),
        )
    return metrics


def read_historical_sales(all_sales_file: str | Path) -> dict[str, float]:
    """Read historical cumulative sales from ALL workbook column Q."""
    return {
        skc: metric.historical_cumulative_sales
        for skc, metric in read_all_product_metrics(all_sales_file).items()
    }


def apply_all_product_metrics(
    records: list[ProductRecord],
    metrics: dict[str, AllProductMetric],
) -> list[ProductRecord]:
    if not metrics:
        return records
    lookup = _build_all_product_metric_lookup(metrics)
    updated: list[ProductRecord] = []
    for record in records:
        metric = _all_product_metric_for_skc(record.skc, lookup)
        updated.append(_with_all_product_metric(record, metric) if metric else record)
    return updated


def all_product_groups(metrics: dict[str, AllProductMetric]) -> list[str]:
    return sorted({metric.group for metric in metrics.values() if metric.group})


def all_product_seasons(metrics: dict[str, AllProductMetric]) -> list[str]:
    return sorted(
        {metric.season for metric in metrics.values() if metric.season},
        key=_season_sort_key,
    )


def filter_records_by_all_groups(
    records: list[ProductRecord],
    metrics: dict[str, AllProductMetric],
    selected_groups: Iterable[str] | None,
) -> list[ProductRecord]:
    if selected_groups is None:
        return records
    selected = {str(group).strip() for group in selected_groups if str(group).strip()}
    if not selected:
        return []
    lookup = _build_all_product_metric_lookup(metrics)
    return [
        record
        for record in records
        if (metric := _all_product_metric_for_skc(record.skc, lookup))
        and metric.group in selected
    ]


def filter_records_by_all_seasons(
    records: list[ProductRecord],
    metrics: dict[str, AllProductMetric],
    selected_seasons: Iterable[str] | None,
) -> list[ProductRecord]:
    if selected_seasons is None:
        return records
    selected = {
        str(season).strip()
        for season in selected_seasons
        if str(season).strip()
    }
    if not selected:
        return []
    lookup = _build_all_product_metric_lookup(metrics)
    return [
        record
        for record in records
        if (metric := _all_product_metric_for_skc(record.skc, lookup))
        and metric.season in selected
    ]


def filter_records_by_stores(
    records: list[ProductRecord],
    selected_stores: Iterable[str] | None,
) -> list[ProductRecord]:
    if selected_stores is None:
        return records
    selected = {
        _canonical_store(str(store).strip())
        for store in selected_stores
        if str(store).strip()
    }
    if not selected:
        return []
    return [record for record in records if _canonical_store(record.store) in selected]


def filter_records_by_skc(
    records: list[ProductRecord],
    selected_skc: Iterable[str] | None,
) -> list[ProductRecord]:
    if selected_skc is None:
        return records
    exact = {str(skc).strip() for skc in selected_skc if str(skc).strip()}
    if not exact:
        return []
    by_style_color = {skc_image_key(skc) for skc in exact}
    return [
        record
        for record in records
        if record.skc in exact or skc_image_key(record.skc) in by_style_color
    ]


def aggregate_records_by_style_color(
    records: list[ProductRecord],
    metrics: dict[str, AllProductMetric] | None = None,
) -> list[ProductRecord]:
    grouped: OrderedDict[tuple[str, str], list[ProductRecord]] = OrderedDict()
    for record in records:
        key = skc_image_key(record.skc)
        grouped.setdefault((record.store, key), []).append(record)
    return [
        _merge_style_color_records(style_color, group_records, metrics or {})
        for (_, style_color), group_records in grouped.items()
    ]


def style_color_keys_with_multiple_seasons(
    records: Iterable[ProductRecord],
) -> set[str]:
    seasons_by_style_color: OrderedDict[str, set[str]] = OrderedDict()
    for record in records:
        for skc in _included_skc_values(record):
            style_color = skc_image_key(skc)
            season_code = skc_season_code(skc) or _record_summary_season(record)
            if style_color and season_code:
                seasons_by_style_color.setdefault(style_color, set()).add(season_code)
    return {
        style_color
        for style_color, seasons in seasons_by_style_color.items()
        if len(seasons) > 1
    }


def store_style_color_keys_with_multiple_seasons(
    records: Iterable[ProductRecord],
) -> set[tuple[str, str]]:
    seasons_by_store_style_color: OrderedDict[tuple[str, str], set[str]] = OrderedDict()
    for record in records:
        store = _canonical_store(record.store)
        for skc in _included_skc_values(record):
            style_color = skc_image_key(skc)
            season_code = skc_season_code(skc) or _record_summary_season(record)
            if store and style_color and season_code:
                seasons_by_store_style_color.setdefault((store, style_color), set()).add(season_code)
    return {
        store_style_color
        for store_style_color, seasons in seasons_by_store_style_color.items()
        if len(seasons) > 1
    }


def filter_records_by_style_color_keys(
    records: list[ProductRecord],
    style_color_keys: Iterable[str],
) -> list[ProductRecord]:
    selected = {str(key).strip() for key in style_color_keys if str(key).strip()}
    if not selected:
        return []
    return [
        record
        for record in records
        if any(skc_image_key(skc) in selected for skc in _included_skc_values(record))
    ]


def filter_records_by_store_style_color_keys(
    records: list[ProductRecord],
    store_style_color_keys: Iterable[tuple[str, str]],
) -> list[ProductRecord]:
    selected = {
        (str(store).strip(), str(style_color).strip())
        for store, style_color in store_style_color_keys
        if str(store).strip() and str(style_color).strip()
    }
    if not selected:
        return []
    return [
        record
        for record in records
        if any(
            (_canonical_store(record.store), skc_image_key(skc)) in selected
            for skc in _included_skc_values(record)
        )
    ]


def _filter_inventory_by_keys(
    inventory_by_skc: dict[str, float],
    style_color_keys: Iterable[str],
) -> dict[str, float]:
    selected = {str(key).strip() for key in style_color_keys if str(key).strip()}
    if not selected:
        return {}
    return {
        skc: qty
        for skc, qty in inventory_by_skc.items()
        if skc_image_key(skc) in selected
    }


def read_skc_filter_file(path: str | Path) -> set[str]:
    filter_path = Path(path)
    suffix = filter_path.suffix.lower()
    if suffix == ".xlsx":
        return _read_skc_filter_xlsx(filter_path)
    if suffix == ".xls":
        return _read_skc_filter_xls(filter_path)
    raise ValueError("SKC filter file must be .xlsx or .xls")


def read_style_color_tag_file(path: str | Path) -> dict[str, str]:
    tag_path = Path(path)
    suffix = tag_path.suffix.lower()
    if suffix == ".xlsx":
        return _read_style_color_tag_xlsx(tag_path)
    if suffix == ".xls":
        return _read_style_color_tag_xls(tag_path)
    raise ValueError("Style-color tag file must be .xlsx or .xls")


def apply_style_color_tags(
    records: list[ProductRecord],
    style_colors: Iterable[str] | Mapping[str, str] | None,
    tag_label: str = "",
) -> list[ProductRecord]:
    tag_map = _style_color_tag_map(style_colors, tag_label)
    if not tag_map:
        return records
    tagged: list[ProductRecord] = []
    for record in records:
        labels = _record_style_color_tag_labels(record, tag_map)
        if labels:
            tagged.append(
                replace(
                    record,
                    custom_tag_label=_merge_custom_tag_labels(
                        (record.custom_tag_label, *labels)
                    ),
                )
            )
        else:
            tagged.append(record)
    return tagged


def _style_color_tag_map(
    style_colors: Iterable[str] | Mapping[str, str] | None,
    tag_label: str = "",
) -> dict[str, str]:
    if not style_colors:
        return {}
    if isinstance(style_colors, Mapping):
        tag_map: dict[str, str] = {}
        for value, label_value in style_colors.items():
            key = _style_color_tag_key(str(value))
            label = str(label_value).strip()
            if key and label:
                tag_map[key] = _merge_custom_tag_labels((tag_map.get(key, ""), label))
        return tag_map

    label = str(tag_label).strip()
    if not label:
        return {}
    return {
        key: label
        for value in style_colors
        if (key := _style_color_tag_key(str(value)))
    }


def _record_style_color_tag_labels(
    record: ProductRecord,
    tag_map: Mapping[str, str],
) -> list[str]:
    labels: list[str] = []
    keys = [skc_image_key(record.skc)]
    keys.extend(skc_image_key(skc) for skc in _included_skc_values(record))
    for key in keys:
        label = tag_map.get(key, "").strip()
        if label and label not in labels:
            labels.append(label)
    return labels


def read_warehouse_inventory(
    sales_file: str | Path,
    metrics: dict[str, AllProductMetric] | None = None,
    selected_groups: Iterable[str] | None = None,
    selected_skc: Iterable[str] | None = None,
    selected_seasons: Iterable[str] | None = None,
) -> float:
    return _read_institution_inventory(
        sales_file,
        (WAREHOUSE_CODE,),
        metrics,
        selected_groups,
        selected_skc,
        selected_seasons,
    )


def read_warehouse_inventory_by_skc(
    sales_file: str | Path,
    metrics: dict[str, AllProductMetric] | None = None,
    selected_groups: Iterable[str] | None = None,
    selected_skc: Iterable[str] | None = None,
    selected_seasons: Iterable[str] | None = None,
    aggregation_mode: str = AGGREGATION_SKC,
) -> dict[str, float]:
    return _read_institution_inventory_by_skc(
        sales_file,
        [WAREHOUSE_CODE],
        metrics,
        selected_groups,
        selected_skc,
        selected_seasons,
        aggregation_mode,
    )


def read_other_institution_inventory(
    sales_file: str | Path,
    metrics: dict[str, AllProductMetric] | None = None,
    selected_groups: Iterable[str] | None = None,
    selected_skc: Iterable[str] | None = None,
    selected_seasons: Iterable[str] | None = None,
) -> float:
    return _read_institution_inventory(
        sales_file,
        OTHER_INSTITUTION_CODES,
        metrics,
        selected_groups,
        selected_skc,
        selected_seasons,
    )


def read_other_institution_inventory_by_skc(
    sales_file: str | Path,
    metrics: dict[str, AllProductMetric] | None = None,
    selected_groups: Iterable[str] | None = None,
    selected_skc: Iterable[str] | None = None,
    selected_seasons: Iterable[str] | None = None,
    aggregation_mode: str = AGGREGATION_SKC,
) -> dict[str, float]:
    return _read_institution_inventory_by_skc(
        sales_file,
        OTHER_INSTITUTION_CODES,
        metrics,
        selected_groups,
        selected_skc,
        selected_seasons,
        aggregation_mode,
    )


def _read_institution_inventory(
    sales_file: str | Path,
    institution_codes: Iterable[str],
    metrics: dict[str, AllProductMetric] | None = None,
    selected_groups: Iterable[str] | None = None,
    selected_skc: Iterable[str] | None = None,
    selected_seasons: Iterable[str] | None = None,
) -> float:
    workbook = xlrd.open_workbook(str(sales_file), on_demand=True)
    sheet = workbook.sheet_by_index(0)
    total_inventory = 0.0
    code_set = {str(code).strip() for code in institution_codes if str(code).strip()}
    selected = (
        {str(group).strip() for group in selected_groups if str(group).strip()}
        if selected_groups is not None
        else None
    )
    selected_season_values = (
        {str(season).strip() for season in selected_seasons if str(season).strip()}
        if selected_seasons is not None
        else None
    )
    lookup = (
        _build_all_product_metric_lookup(metrics or {})
        if selected is not None or selected_season_values is not None
        else None
    )
    exact_skc = {str(skc).strip() for skc in selected_skc if str(skc).strip()} if selected_skc is not None else None
    style_color_skc = {skc_image_key(skc) for skc in exact_skc} if exact_skc is not None else None
    for row_index in range(7, sheet.nrows):
        product_value = sheet.cell_value(row_index, 0)
        store = str(sheet.cell_value(row_index, 1)).strip()
        if store not in code_set or not isinstance(product_value, str):
            continue
        skc = product_value.strip()
        if not skc or not any(char.isalpha() for char in skc):
            continue
        metric = _all_product_metric_for_skc(skc, lookup) if lookup else None
        if selected is not None:
            if metric is None or metric.group not in selected:
                continue
        if selected_season_values is not None:
            if metric is None or metric.season not in selected_season_values:
                continue
        if exact_skc is not None:
            if skc not in exact_skc and skc_image_key(skc) not in style_color_skc:
                continue
        total_inventory += _to_float(sheet.cell_value(row_index, 14))
    return total_inventory


def _read_institution_inventory_by_skc(
    sales_file: str | Path,
    institution_codes: Iterable[str],
    metrics: dict[str, AllProductMetric] | None = None,
    selected_groups: Iterable[str] | None = None,
    selected_skc: Iterable[str] | None = None,
    selected_seasons: Iterable[str] | None = None,
    aggregation_mode: str = AGGREGATION_SKC,
) -> dict[str, float]:
    _validate_aggregation_mode(aggregation_mode)
    workbook = xlrd.open_workbook(str(sales_file), on_demand=True)
    sheet = workbook.sheet_by_index(0)
    inventory_by_skc: dict[str, float] = {}
    code_set = {str(code).strip() for code in institution_codes if str(code).strip()}
    selected = (
        {str(group).strip() for group in selected_groups if str(group).strip()}
        if selected_groups is not None
        else None
    )
    selected_season_values = (
        {str(season).strip() for season in selected_seasons if str(season).strip()}
        if selected_seasons is not None
        else None
    )
    lookup = (
        _build_all_product_metric_lookup(metrics or {})
        if selected is not None or selected_season_values is not None
        else None
    )
    exact_skc = {str(skc).strip() for skc in selected_skc if str(skc).strip()} if selected_skc is not None else None
    style_color_skc = {skc_image_key(skc) for skc in exact_skc} if exact_skc is not None else None
    for row_index in range(7, sheet.nrows):
        product_value = sheet.cell_value(row_index, 0)
        store = str(sheet.cell_value(row_index, 1)).strip()
        if store not in code_set or not isinstance(product_value, str):
            continue
        skc = product_value.strip()
        if not skc or not any(char.isalpha() for char in skc):
            continue
        metric = _all_product_metric_for_skc(skc, lookup) if lookup else None
        if selected is not None:
            if metric is None or metric.group not in selected:
                continue
        if selected_season_values is not None:
            if metric is None or metric.season not in selected_season_values:
                continue
        if exact_skc is not None:
            if skc not in exact_skc and skc_image_key(skc) not in style_color_skc:
                continue
        key = skc_image_key(skc) if _uses_style_color_aggregation(aggregation_mode) else skc
        inventory_by_skc[key] = inventory_by_skc.get(key, 0.0) + _to_float(sheet.cell_value(row_index, 14))
    return inventory_by_skc


def build_store_reports(
    records: list[ProductRecord], period: str, top_n: int = 20
) -> list[StoreReport]:
    grouped: OrderedDict[str, OrderedDict[str, ProductRecord]] = OrderedDict()
    for record in records:
        store = _canonical_store(record.store)
        if _is_excluded_store(record.store):
            continue
        canonical_record = _with_store(record, store)
        store_records = grouped.setdefault(store, OrderedDict())
        existing = store_records.get(record.skc)
        store_records[record.skc] = (
            _merge_product_records(existing, canonical_record)
            if existing
            else canonical_record
        )

    return [
        build_store_report(store, list(store_records.values()), period, top_n)
        for store, store_records in grouped.items()
    ]


def build_national_report(
    reports: list[StoreReport],
    period: str,
    historical_sales: dict[str, float] | None = None,
    all_product_metrics: dict[str, AllProductMetric] | None = None,
    warehouse_inventory: float = 0.0,
    warehouse_inventory_by_skc: dict[str, float] | None = None,
    fragrance_warehouse_inventory: float = 0.0,
    other_institution_inventory: float = 0.0,
    other_inventory_by_skc: dict[str, float] | None = None,
    other_institution_codes: Iterable[str] | None = None,
    other_institution_report: StoreReport | None = None,
    include_season_summary: bool = True,
    season_from: str | None = None,
    season_to: str | None = None,
    season_ranges: Iterable[SeasonRangeSpec] | None = None,
    season_summary: SeasonSummary | None = None,
    previous_sales_by_skc: Mapping[str, float] | None = None,
) -> NationalReport:
    by_skc: OrderedDict[str, ProductRecord] = OrderedDict()
    display_reports = reports + ([other_institution_report] if other_institution_report else [])
    for report in display_reports:
        for record in report.records:
            national_record = _with_store(record, "全国")
            existing = by_skc.get(record.skc)
            by_skc[record.skc] = (
                _merge_product_records(existing, national_record)
                if existing
                else national_record
            )

    historical_lookup = _build_historical_sales_lookup(historical_sales)
    metric_lookup = _build_all_product_metric_lookup(all_product_metrics or {})
    warehouse_lookup = _build_inventory_lookup(warehouse_inventory_by_skc)
    other_inventory_lookup = _build_inventory_lookup(other_inventory_by_skc)
    _add_inventory_only_products(
        by_skc,
        warehouse_lookup,
        other_inventory_lookup,
        metric_lookup,
    )
    products = [
        _with_other_inventory(
            _with_warehouse_inventory(
                _with_historical_cumulative_sales(
                    record,
                    _historical_sales_for_skc(record.skc, historical_lookup),
                ),
                _inventory_for_record(record, warehouse_lookup),
            ),
            _inventory_for_record(record, other_inventory_lookup),
        )
        for record in by_skc.values()
    ]
    if previous_sales_by_skc is not None:
        previous_sales_lookup = {
            str(skc).strip(): _to_float(value)
            for skc, value in previous_sales_by_skc.items()
            if str(skc).strip()
        }
        products = [
            _with_previous_sales(record, previous_sales_lookup.get(record.skc, 0.0))
            for record in products
        ]
    sold_out_products = [
        record for record in products if record.sales > 0 and record.inventory == 0
    ]
    sold_out_products.sort(key=lambda record: (-record.sales, record.skc))
    sold_out_skc = {record.skc for record in sold_out_products}
    sold_products = [
        record
        for record in products
        if record.sales > 0 and record.skc not in sold_out_skc
    ]
    sold_products.sort(key=lambda record: (-record.sales, -record.inventory, record.skc))
    unsold_products = [record for record in products if record.sales == 0]
    unsold_products.sort(key=lambda record: (-record.inventory, record.skc))
    return_products = [record for record in products if record.sales < 0]
    return_products.sort(key=lambda record: (record.sales, -record.inventory, record.skc))
    all_products = sold_products + sold_out_products + unsold_products + return_products

    store_inventory = sum(record.inventory for record in products)
    total_inventory = store_inventory + warehouse_inventory + other_institution_inventory
    total_sales = sum(record.sales for record in products)
    total_cumulative_sales = sum(record.cumulative_sales for record in products)
    kpis: OrderedDict[str, float] = OrderedDict(
        [
            ("门店数", len(reports)),
            ("SKC数", len(products)),
            ("库存", total_inventory),
            ("销售", total_sales),
            ("售罄率", _safe_percent(total_sales, total_sales + total_inventory)),
            ("累销数量", total_cumulative_sales),
            ("已售SKC", _unique_style_color_count(sold_products)),
            ("未售SKC", _unique_style_color_count(unsold_products)),
            ("售罄SKC数", len(sold_out_products)),
        ]
    )

    return NationalReport(
        period=period,
        store_reports=display_reports,
        kpis=kpis,
        all_products=all_products,
        sold_products=sold_products,
        unsold_products=unsold_products,
        return_products=return_products,
        sold_out_products=sold_out_products,
        store_inventory=store_inventory,
        fragrance_warehouse_inventory=fragrance_warehouse_inventory,
        warehouse_inventory=warehouse_inventory,
        other_institution_inventory=other_institution_inventory,
        other_institution_codes=tuple(
            code
            for code in (other_institution_codes or ())
            if str(code).strip()
        ),
        season_summary=(
            None
            if not include_season_summary
            else (
                season_summary
                if season_summary is not None
                else build_season_summary(
                    products,
                    season_from,
                    season_to,
                    season_ranges=season_ranges,
                )
            )
        ),
    )


def _add_inventory_only_products(
    by_skc: OrderedDict[str, ProductRecord],
    warehouse_lookup: tuple[dict[str, float], dict[str, float]],
    other_inventory_lookup: tuple[dict[str, float], dict[str, float]],
    metric_lookup: tuple[dict[str, AllProductMetric], dict[str, AllProductMetric]],
) -> None:
    warehouse_exact, _ = warehouse_lookup
    other_exact, _ = other_inventory_lookup
    for skc in OrderedDict.fromkeys((*warehouse_exact.keys(), *other_exact.keys())):
        if skc in by_skc:
            continue
        if _to_float(warehouse_exact.get(skc, 0.0)) <= 0 and _to_float(other_exact.get(skc, 0.0)) <= 0:
            continue
        by_skc[skc] = _inventory_only_product_record(skc, _all_product_metric_for_skc(skc, metric_lookup))


def _inventory_only_product_record(
    skc: str,
    metric: AllProductMetric | None,
) -> ProductRecord:
    record = ProductRecord(
        skc=skc,
        store="全国",
        region="全国",
        price=_to_float(metric.price) if metric else 0.0,
        discount=_to_float(metric.discount) if metric else 0.0,
        season=str(metric.season).strip() if metric else "",
        category=str(metric.category).strip() if metric else "",
        inventory=0.0,
        sales=0.0,
        sell_through=0.0,
        actual_inventory=0.0,
        cumulative_sales=0.0,
        purchase_sales_rate=0.0,
    )
    if metric is not None:
        return _with_all_product_metric(record, metric)
    return record


def _empty_kpis_like(kpis: Mapping[str, float]) -> OrderedDict[str, float]:
    return OrderedDict((label, 0.0) for label in kpis)


def _record_sales_lookup_by_store(
    records: Iterable[ProductRecord],
) -> dict[tuple[str, str], float]:
    lookup: dict[tuple[str, str], float] = {}
    for record in records:
        key = (_canonical_store(record.store), record.skc)
        lookup[key] = lookup.get(key, 0.0) + record.sales
    return lookup


def _record_sales_lookup_by_skc(
    records: Iterable[ProductRecord],
) -> dict[str, float]:
    lookup: dict[str, float] = {}
    for record in records:
        key = str(record.skc).strip()
        if not key:
            continue
        lookup[key] = lookup.get(key, 0.0) + record.sales
    return lookup


def _apply_previous_sales_to_records(
    records: list[ProductRecord],
    previous_records: Iterable[ProductRecord],
) -> list[ProductRecord]:
    previous_sales_lookup = _record_sales_lookup_by_store(previous_records)
    # The store report later merges alias codes such as C87C -> C878 and C848 -> C638.
    # If we attach the same previous-sales value to every raw alias row first, the merge
    # step would count that previous value multiple times. Keep one previous-sales value
    # per canonical store/SKC pair so the post-merge total stays aligned with the source.
    seen_keys: set[tuple[str, str]] = set()
    updated: list[ProductRecord] = []
    for record in records:
        key = (_canonical_store(record.store), record.skc)
        previous_sales = previous_sales_lookup.get(key, 0.0) if key not in seen_keys else 0.0
        seen_keys.add(key)
        updated.append(_with_previous_sales(record, previous_sales))
    return updated


def _attach_previous_period_to_store_report(
    report: StoreReport,
    previous_report: StoreReport | None,
    previous_period: str,
) -> StoreReport:
    previous_kpis = (
        OrderedDict(previous_report.kpis.items())
        if previous_report is not None
        else _empty_kpis_like(report.kpis)
    )
    return replace(
        report,
        previous_period=previous_period,
        previous_kpis=previous_kpis,
    )


def _attach_previous_period_to_store_reports(
    reports: list[StoreReport],
    previous_reports: Iterable[StoreReport],
    previous_period: str,
) -> list[StoreReport]:
    previous_lookup = {
        _canonical_store(report.store): report
        for report in previous_reports
    }
    return [
        _attach_previous_period_to_store_report(
            report,
            previous_lookup.get(_canonical_store(report.store)),
            previous_period,
        )
        for report in reports
    ]


def _attach_previous_period_to_national_report(
    national: NationalReport,
    previous_national: NationalReport | None,
    previous_period: str,
) -> NationalReport:
    previous_kpis = (
        OrderedDict(previous_national.kpis.items())
        if previous_national is not None
        else _empty_kpis_like(national.kpis)
    )
    return replace(
        national,
        previous_period=previous_period,
        previous_kpis=previous_kpis,
    )


def build_season_summary(
    records: list[ProductRecord],
    season_from: str | None = None,
    season_to: str | None = None,
    season_ranges: Iterable[SeasonRangeSpec] | None = None,
) -> SeasonSummary:
    return _build_season_summary_from_items(
        _season_metric_items_for_records(records),
        season_from,
        season_to,
        season_ranges,
    )


def _all_only_product_records(
    metrics: dict[str, AllProductMetric],
    existing_records: OrderedDict[str, ProductRecord],
) -> list[ProductRecord]:
    existing_keys: set[str] = set()
    for record in existing_records.values():
        existing_keys.add(record.skc)
        existing_keys.add(skc_image_key(record.skc))
        for included_skc in _included_skc_values(record):
            existing_keys.add(included_skc)
            existing_keys.add(skc_image_key(included_skc))

    records: list[ProductRecord] = []
    for skc, metric in metrics.items():
        if skc in existing_keys or skc_image_key(skc) in existing_keys:
            continue
        records.append(
            ProductRecord(
                skc=skc,
                store="全国",
                region="全国",
                price=metric.price,
                discount=metric.discount,
                season=metric.season,
                category=metric.category,
                inventory=metric.inventory,
                sales=0.0,
                sell_through=0.0,
                actual_inventory=metric.inventory,
                cumulative_sales=0.0,
                purchase_sales_rate=0.0,
                historical_cumulative_sales=metric.historical_cumulative_sales,
                metric_season=metric.season,
                is_kids=_is_kids_group(metric.group),
                is_ip=_is_ip_group(metric.group),
                is_dellalo=_is_dellalo_group(metric.group),
            )
        )
    records.sort(key=lambda record: (-record.inventory, record.skc))
    return records


def build_all_product_season_summary(
    metrics: dict[str, AllProductMetric],
    selected_groups: Iterable[str] | None = None,
    selected_skc: Iterable[str] | None = None,
    selected_seasons: Iterable[str] | None = None,
    period_sales_records: Iterable[ProductRecord] | None = None,
    previous_period_sales_records: Iterable[ProductRecord] | None = None,
    season_from: str | None = None,
    season_to: str | None = None,
    season_ranges: Iterable[SeasonRangeSpec] | None = None,
) -> SeasonSummary:
    selected = (
        {str(group).strip() for group in selected_groups if str(group).strip()}
        if selected_groups is not None
        else None
    )
    exact_skc = (
        {str(skc).strip() for skc in selected_skc if str(skc).strip()}
        if selected_skc is not None
        else None
    )
    style_color_skc = {skc_image_key(skc) for skc in exact_skc} if exact_skc is not None else None
    season_selected = (
        {str(season).strip() for season in selected_seasons if str(season).strip()}
        if selected_seasons is not None
        else None
    )
    period_sales_by_skc = (
        _period_sales_by_metric_skc(period_sales_records, metrics)
        if period_sales_records is not None
        else None
    )
    previous_period_sales_by_skc = (
        _period_sales_by_metric_skc(previous_period_sales_records, metrics)
        if previous_period_sales_records is not None
        else None
    )
    items: list[SeasonMetricItem] = []
    for skc, metric in metrics.items():
        if selected is not None and metric.group not in selected:
            continue
        if exact_skc is not None and skc not in exact_skc and skc_image_key(skc) not in style_color_skc:
            continue
        if season_selected is not None and metric.season not in season_selected:
            continue
        sales = (
            period_sales_by_skc.get(skc, 0.0)
            if period_sales_by_skc is not None
            else metric.sales
        )
        items.append(
            SeasonMetricItem(
                product_key=skc,
                season=metric.season,
                inventory=metric.inventory,
                sales=sales,
                discount=metric.discount,
                price=metric.price,
                previous_sales=(
                    previous_period_sales_by_skc.get(skc, 0.0)
                    if previous_period_sales_by_skc is not None
                    else 0.0
                ),
                historical_cumulative_sales=metric.historical_cumulative_sales,
                historical_key=skc,
            )
        )
    return _build_season_summary_from_items(
        items,
        season_from,
        season_to,
        season_ranges,
    )


def _period_sales_by_metric_skc(
    records: Iterable[ProductRecord],
    metrics: dict[str, AllProductMetric],
) -> dict[str, float]:
    by_style_color: dict[str, str] = {}
    for skc in metrics:
        by_style_color.setdefault(skc_image_key(skc), skc)

    sales_by_skc: dict[str, float] = {}
    for record in records:
        record_skc = str(record.skc).strip()
        metric_skc = (
            record_skc
            if record_skc in metrics
            else by_style_color.get(skc_image_key(record_skc), "")
        )
        if not metric_skc:
            continue
        sales_by_skc[metric_skc] = sales_by_skc.get(metric_skc, 0.0) + record.sales
    return sales_by_skc


def _build_season_summary_from_items(
    all_items: list[SeasonMetricItem],
    season_from: str | None = None,
    season_to: str | None = None,
    season_ranges: Iterable[SeasonRangeSpec] | None = None,
) -> SeasonSummary:
    normalized_from = str(season_from or "").strip()
    normalized_to = str(season_to or "").strip()
    normalized_ranges = _normalize_season_ranges(season_ranges)
    if normalized_ranges:
        selected_items = [
            item
            for item in all_items
            if any(
                _season_in_range(item.season, range_from, range_to)
                for _, range_from, range_to in normalized_ranges
            )
        ]
        normalized_from = normalized_ranges[0][1]
        normalized_to = normalized_ranges[-1][2]
    else:
        selected_items = [
            item
            for item in all_items
            if _season_in_range(item.season, normalized_from, normalized_to)
        ]

    by_season: OrderedDict[str, list[SeasonMetricItem]] = OrderedDict()
    for item in sorted(
        selected_items,
        key=lambda value: (_season_sort_key(value.season), value.product_key),
    ):
        if not item.season:
            continue
        by_season.setdefault(item.season, []).append(item)

    detail_rows = [
        _season_summary_row_from_items(season, season_items)
        for season, season_items in by_season.items()
    ]

    if normalized_ranges:
        segment_rows = [
            _season_summary_row_from_items(
                label,
                [
                    item
                    for item in all_items
                    if _season_in_range(item.season, range_from, range_to)
                ],
                is_total=True,
            )
            for label, range_from, range_to in normalized_ranges
        ]
    else:
        default_ranges = _default_three_season_ranges(
            sorted(
                {item.season for item in selected_items if item.season},
                key=_season_sort_key,
            )
        )
        segment_rows = [
            _season_summary_row_from_items(
                label,
                [
                    item
                    for item in selected_items
                    if _season_in_range(item.season, range_from, range_to)
                ],
                is_total=True,
            )
            for label, range_from, range_to in default_ranges
        ]

    return SeasonSummary(
        detail_rows=detail_rows,
        segment_rows=segment_rows,
        all_total=_season_summary_row_from_items("全部季节总计", all_items, is_total=True),
        season_from=normalized_from,
        season_to=normalized_to,
        season_ranges=tuple(normalized_ranges),
    )


def generate_reports(
    skc_file: str | Path,
    sales_file: str | Path,
    output_dir: str | Path,
    top_n: int = 20,
    include_warehouse: bool = False,
    progress: ProgressCallback | None = None,
    all_sales_file: str | Path | None = None,
    previous_sales_file: str | Path | None = None,
    all_group_filter: Iterable[str] | None = None,
    season_filter: Iterable[str] | None = None,
    export_scope: str = EXPORT_SCOPE_STORE,
    store_filter: Iterable[str] | None = None,
    skc_filter_file: str | Path | None = None,
    skc_filter: Iterable[str] | None = None,
    aggregation_mode: str = AGGREGATION_SKC,
    season_from: str | None = None,
    season_to: str | None = None,
    season_ranges: Iterable[SeasonRangeSpec] | None = None,
    include_season_summary: bool = True,
    style_color_tag_file: str | Path | None = None,
    style_color_tag_label: str = "",
    style_color_tags: Iterable[str] | None = None,
    hidden_fields: Iterable[str] | None = None,
) -> ReportResult:
    skc_path = Path(skc_file)
    sales_path = Path(sales_file)
    output_path = Path(output_dir)
    output_path.mkdir(parents=True, exist_ok=True)

    if top_n < 1:
        raise ValueError("top_n must be at least 1")
    _validate_export_scope(export_scope)
    _validate_aggregation_mode(aggregation_mode)
    if not skc_path.exists():
        raise FileNotFoundError(f"SKC file not found: {skc_path}")
    if not sales_path.exists():
        raise FileNotFoundError(f"Sales file not found: {sales_path}")
    historical_path = Path(all_sales_file) if all_sales_file else _find_historical_sales_file(sales_path)
    if all_sales_file and historical_path and not historical_path.exists():
        raise FileNotFoundError(f"ALL sales file not found: {historical_path}")
    previous_sales_path = Path(previous_sales_file) if previous_sales_file else None
    if previous_sales_path and not previous_sales_path.exists():
        raise FileNotFoundError(f"Previous sales file not found: {previous_sales_path}")
    skc_filter_path = Path(skc_filter_file) if skc_filter_file else None
    if skc_filter_path and not skc_filter_path.exists():
        raise FileNotFoundError(f"SKC filter file not found: {skc_filter_path}")
    style_color_tag_path = Path(style_color_tag_file) if style_color_tag_file else None
    if style_color_tag_path and not style_color_tag_path.exists():
        raise FileNotFoundError(f"Style-color tag file not found: {style_color_tag_path}")
    normalized_hidden_fields = _normalize_hidden_fields(hidden_fields)

    period = parse_sales_period(sales_path)
    if normalized_hidden_fields:
        _emit(progress, _hidden_field_log_text(normalized_hidden_fields))
    _emit(progress, "读取销售数据...")
    records = read_sales_records(sales_path, include_warehouse=include_warehouse)
    other_sales_records = read_other_institution_sales_records(sales_path)
    if not records:
        raise ValueError("No retail store records were found in the sales file.")
    records = filter_records_by_stores(records, store_filter)
    selected_skc: set[str] | None = (
        {str(skc).strip() for skc in skc_filter if str(skc).strip()}
        if skc_filter is not None
        else None
    )
    if skc_filter_path:
        _emit(progress, f"读取SKC筛选文件: {skc_filter_path.name}")
        selected_skc = read_skc_filter_file(skc_filter_path)
    records = filter_records_by_skc(records, selected_skc)
    other_sales_records = filter_records_by_skc(other_sales_records, selected_skc)
    selected_seasons: set[str] | None = (
        {str(season).strip() for season in season_filter if str(season).strip()}
        if season_filter is not None
        else None
    )
    historical_sales: dict[str, float] = {}
    all_product_metrics: dict[str, AllProductMetric] = {}
    all_product_season_summary: SeasonSummary | None = None
    multi_season_style_colors: set[str] | None = None
    multi_season_store_style_colors: set[tuple[str, str]] | None = None
    previous_sales_lookup_by_skc: dict[str, float] = {}
    if historical_path and historical_path.exists():
        _emit(progress, f"读取ALL折扣与历史累计销量: {historical_path.name}")
        all_product_metrics = read_all_product_metrics(historical_path)
        if all_group_filter is not None:
            records = filter_records_by_all_groups(
                records,
                all_product_metrics,
                all_group_filter,
            )
            other_sales_records = filter_records_by_all_groups(
                other_sales_records,
                all_product_metrics,
                all_group_filter,
            )
        if selected_seasons is not None:
            records = filter_records_by_all_seasons(
                records,
                all_product_metrics,
                selected_seasons,
            )
            other_sales_records = filter_records_by_all_seasons(
                other_sales_records,
                all_product_metrics,
                selected_seasons,
            )
        records = apply_all_product_metrics(records, all_product_metrics)
        other_sales_records = apply_all_product_metrics(other_sales_records, all_product_metrics)
        if aggregation_mode == AGGREGATION_STYLE_COLOR_MULTI_SEASON:
            _emit(progress, "筛选出现多个季节的款号+颜色...")
            if export_scope == EXPORT_SCOPE_STORE:
                multi_season_store_style_colors = store_style_color_keys_with_multiple_seasons(
                    records + other_sales_records
                )
                multi_season_style_colors = {
                    style_color for _, style_color in multi_season_store_style_colors
                }
                records = filter_records_by_store_style_color_keys(records, multi_season_store_style_colors)
                other_sales_records = filter_records_by_store_style_color_keys(
                    other_sales_records,
                    multi_season_store_style_colors,
                )
            else:
                multi_season_style_colors = style_color_keys_with_multiple_seasons(
                    records + other_sales_records
                )
                records = filter_records_by_style_color_keys(records, multi_season_style_colors)
                other_sales_records = filter_records_by_style_color_keys(
                    other_sales_records,
                    multi_season_style_colors,
                )
        historical_sales = {
            skc: metric.historical_cumulative_sales
            for skc, metric in all_product_metrics.items()
        }
    elif all_group_filter is not None or selected_seasons is not None:
        raise ValueError("ALL sales file is required for group or season filtering.")

    if aggregation_mode == AGGREGATION_STYLE_COLOR_MULTI_SEASON and multi_season_style_colors is None:
        _emit(progress, "筛选出现多个季节的款号+颜色...")
        if export_scope == EXPORT_SCOPE_STORE:
            multi_season_store_style_colors = store_style_color_keys_with_multiple_seasons(
                records + other_sales_records
            )
            multi_season_style_colors = {
                style_color for _, style_color in multi_season_store_style_colors
            }
            records = filter_records_by_store_style_color_keys(records, multi_season_store_style_colors)
            other_sales_records = filter_records_by_store_style_color_keys(
                other_sales_records,
                multi_season_store_style_colors,
            )
        else:
            multi_season_style_colors = style_color_keys_with_multiple_seasons(
                records + other_sales_records
            )
            records = filter_records_by_style_color_keys(records, multi_season_style_colors)
            other_sales_records = filter_records_by_style_color_keys(
                other_sales_records,
                multi_season_style_colors,
            )

    if _uses_style_color_aggregation(aggregation_mode):
        _emit(progress, "按款号+颜色汇总商品数据...")
        records = aggregate_records_by_style_color(records, all_product_metrics)
        other_sales_records = aggregate_records_by_style_color(other_sales_records, all_product_metrics)

    style_color_tag_values = list(style_color_tags) if style_color_tags is not None else None
    style_color_tag_map: dict[str, str] = {}
    if style_color_tag_values is not None:
        valid_style_color_keys = [
            key
            for value in style_color_tag_values
            if (key := _style_color_tag_key(str(value)))
        ]
        if valid_style_color_keys and not str(style_color_tag_label).strip():
            raise ValueError("Style-color tag label is required when style_color_tags are provided.")
        style_color_tag_map.update(
            _style_color_tag_map(style_color_tag_values, style_color_tag_label)
        )
    if style_color_tag_path:
        _emit(progress, f"读取款号+颜色标签文件: {style_color_tag_path.name}")
        imported_tag_map = read_style_color_tag_file(style_color_tag_path)
        for key, label in imported_tag_map.items():
            style_color_tag_map[key] = _merge_custom_tag_labels(
                (style_color_tag_map.get(key, ""), label)
            )
    if style_color_tag_map:
        records = apply_style_color_tags(records, style_color_tag_map)
        other_sales_records = apply_style_color_tags(other_sales_records, style_color_tag_map)

    previous_period = ""
    previous_records: list[ProductRecord] = []
    previous_other_sales_records: list[ProductRecord] = []
    previous_reports: list[StoreReport] = []
    previous_other_institution_report: StoreReport | None = None
    previous_national_report: NationalReport | None = None
    if previous_sales_path:
        previous_period = parse_sales_period(previous_sales_path)
        _emit(progress, f"读取上一销售周期数据: {previous_sales_path.name}")
        previous_records = read_sales_records(
            previous_sales_path,
            include_warehouse=include_warehouse,
        )
        previous_other_sales_records = read_other_institution_sales_records(previous_sales_path)
        previous_records = filter_records_by_stores(previous_records, store_filter)
        previous_records = filter_records_by_skc(previous_records, selected_skc)
        previous_other_sales_records = filter_records_by_skc(previous_other_sales_records, selected_skc)
        if all_product_metrics:
            if all_group_filter is not None:
                previous_records = filter_records_by_all_groups(
                    previous_records,
                    all_product_metrics,
                    all_group_filter,
                )
                previous_other_sales_records = filter_records_by_all_groups(
                    previous_other_sales_records,
                    all_product_metrics,
                    all_group_filter,
                )
            if selected_seasons is not None:
                previous_records = filter_records_by_all_seasons(
                    previous_records,
                    all_product_metrics,
                    selected_seasons,
                )
                previous_other_sales_records = filter_records_by_all_seasons(
                    previous_other_sales_records,
                    all_product_metrics,
                    selected_seasons,
                )
            previous_records = apply_all_product_metrics(previous_records, all_product_metrics)
            previous_other_sales_records = apply_all_product_metrics(
                previous_other_sales_records,
                all_product_metrics,
            )
        if aggregation_mode == AGGREGATION_STYLE_COLOR_MULTI_SEASON:
            if export_scope == EXPORT_SCOPE_STORE:
                previous_records = filter_records_by_store_style_color_keys(
                    previous_records,
                    multi_season_store_style_colors or set(),
                )
                previous_other_sales_records = filter_records_by_store_style_color_keys(
                    previous_other_sales_records,
                    multi_season_store_style_colors or set(),
                )
            else:
                previous_records = filter_records_by_style_color_keys(
                    previous_records,
                    multi_season_style_colors or set(),
                )
                previous_other_sales_records = filter_records_by_style_color_keys(
                    previous_other_sales_records,
                    multi_season_style_colors or set(),
                )
        if _uses_style_color_aggregation(aggregation_mode):
            previous_records = aggregate_records_by_style_color(previous_records, all_product_metrics)
            previous_other_sales_records = aggregate_records_by_style_color(
                previous_other_sales_records,
                all_product_metrics,
            )
        if style_color_tag_map:
            previous_records = apply_style_color_tags(previous_records, style_color_tag_map)
            previous_other_sales_records = apply_style_color_tags(
                previous_other_sales_records,
                style_color_tag_map,
            )
        previous_sales_lookup_by_skc = _record_sales_lookup_by_skc(
            previous_records + previous_other_sales_records
        )
        records = _apply_previous_sales_to_records(
            records,
            previous_records + previous_other_sales_records,
        )
        other_sales_records = _apply_previous_sales_to_records(
            other_sales_records,
            previous_records + previous_other_sales_records,
        )

    if include_season_summary and all_product_metrics:
        all_product_season_summary = build_all_product_season_summary(
            all_product_metrics,
            selected_groups=all_group_filter,
            selected_skc=(
                multi_season_style_colors
                if aggregation_mode == AGGREGATION_STYLE_COLOR_MULTI_SEASON
                else selected_skc
            ),
            selected_seasons=selected_seasons,
            period_sales_records=records + other_sales_records,
            previous_period_sales_records=previous_records + previous_other_sales_records,
            season_from=season_from,
            season_to=season_to,
            season_ranges=season_ranges,
        )

    warehouse_inventory_by_skc = read_warehouse_inventory_by_skc(
        sales_path,
        all_product_metrics,
        all_group_filter,
        selected_skc,
        selected_seasons,
        aggregation_mode=aggregation_mode,
    )
    if aggregation_mode == AGGREGATION_STYLE_COLOR_MULTI_SEASON:
        warehouse_inventory_by_skc = _filter_inventory_by_keys(
            warehouse_inventory_by_skc,
            multi_season_style_colors or set(),
        )
    warehouse_inventory = sum(warehouse_inventory_by_skc.values())
    fragrance_warehouse_inventory = sum(
        record.inventory
        for record in records
        if str(record.store).strip() == FRAGRANCE_WAREHOUSE_CODE
    )
    other_inventory_by_skc = read_other_institution_inventory_by_skc(
        sales_path,
        all_product_metrics,
        all_group_filter,
        selected_skc,
        selected_seasons,
        aggregation_mode=aggregation_mode,
    )
    if aggregation_mode == AGGREGATION_STYLE_COLOR_MULTI_SEASON:
        other_inventory_by_skc = _filter_inventory_by_keys(
            other_inventory_by_skc,
            multi_season_style_colors or set(),
        )
    other_institution_inventory = sum(other_inventory_by_skc.values())

    previous_warehouse_inventory_by_skc: dict[str, float] = {}
    previous_other_inventory_by_skc: dict[str, float] = {}
    previous_warehouse_inventory = 0.0
    previous_fragrance_warehouse_inventory = 0.0
    previous_other_institution_inventory = 0.0
    if previous_sales_path:
        previous_warehouse_inventory_by_skc = read_warehouse_inventory_by_skc(
            previous_sales_path,
            all_product_metrics,
            all_group_filter,
            selected_skc,
            selected_seasons,
            aggregation_mode=aggregation_mode,
        )
        if aggregation_mode == AGGREGATION_STYLE_COLOR_MULTI_SEASON:
            previous_warehouse_inventory_by_skc = _filter_inventory_by_keys(
                previous_warehouse_inventory_by_skc,
                multi_season_style_colors or set(),
            )
        previous_warehouse_inventory = sum(previous_warehouse_inventory_by_skc.values())
        previous_fragrance_warehouse_inventory = sum(
            record.inventory
            for record in previous_records
            if str(record.store).strip() == FRAGRANCE_WAREHOUSE_CODE
        )
        previous_other_inventory_by_skc = read_other_institution_inventory_by_skc(
            previous_sales_path,
            all_product_metrics,
            all_group_filter,
            selected_skc,
            selected_seasons,
            aggregation_mode=aggregation_mode,
        )
        if aggregation_mode == AGGREGATION_STYLE_COLOR_MULTI_SEASON:
            previous_other_inventory_by_skc = _filter_inventory_by_keys(
                previous_other_inventory_by_skc,
                multi_season_style_colors or set(),
            )
        previous_other_institution_inventory = sum(previous_other_inventory_by_skc.values())

    reports = build_store_reports(records, period, top_n=top_n)
    if not reports:
        raise ValueError("No retail store records matched the selected filters.")
    other_reports = build_store_reports(other_sales_records, period, top_n=top_n)
    other_institution_report = other_reports[0] if other_reports else None
    if previous_sales_path:
        previous_reports = build_store_reports(previous_records, previous_period, top_n=top_n)
        previous_other_reports = build_store_reports(
            previous_other_sales_records,
            previous_period,
            top_n=top_n,
        )
        previous_other_institution_report = (
            previous_other_reports[0]
            if previous_other_reports
            else None
        )
        reports = _attach_previous_period_to_store_reports(
            reports,
            previous_reports,
            previous_period,
        )
        if other_institution_report is not None:
            other_institution_report = _attach_previous_period_to_store_report(
                other_institution_report,
                previous_other_institution_report,
                previous_period,
            )

    national_report = build_national_report(
        reports,
        period,
        historical_sales=historical_sales,
        all_product_metrics=all_product_metrics,
        warehouse_inventory=warehouse_inventory,
        warehouse_inventory_by_skc=warehouse_inventory_by_skc,
        fragrance_warehouse_inventory=fragrance_warehouse_inventory,
        other_institution_inventory=other_institution_inventory,
        other_inventory_by_skc=other_inventory_by_skc,
        other_institution_codes=OTHER_INSTITUTION_CODES,
        other_institution_report=other_institution_report,
        include_season_summary=include_season_summary,
        season_from=season_from,
        season_to=season_to,
        season_ranges=season_ranges,
        season_summary=all_product_season_summary,
        previous_sales_by_skc=previous_sales_lookup_by_skc or None,
    )
    if previous_sales_path:
        previous_national_report = build_national_report(
            previous_reports,
            previous_period,
            historical_sales=historical_sales,
            all_product_metrics=all_product_metrics,
            warehouse_inventory=previous_warehouse_inventory,
            warehouse_inventory_by_skc=previous_warehouse_inventory_by_skc,
            fragrance_warehouse_inventory=previous_fragrance_warehouse_inventory,
            other_institution_inventory=previous_other_institution_inventory,
            other_inventory_by_skc=previous_other_inventory_by_skc,
            other_institution_codes=OTHER_INSTITUTION_CODES,
            other_institution_report=previous_other_institution_report,
            include_season_summary=False,
        )
        national_report = _attach_previous_period_to_national_report(
            national_report,
            previous_national_report,
            previous_period,
        )
        if previous_sales_lookup_by_skc:
            national_previous_kpis = OrderedDict(national_report.previous_kpis.items())
            national_previous_kpis["销售"] = sum(
                record.previous_sales for record in national_report.all_products
            )
            national_report = replace(
                national_report,
                previous_kpis=national_previous_kpis,
            )

    image_sources = _image_sources_for_reports(reports, national_report)
    wanted_skc = set(image_sources)

    with tempfile.TemporaryDirectory(prefix="product_report_images_") as temp_dir:
        _emit(progress, "提取商品图片...")
        images = extract_skc_images(
            skc_path,
            Path(temp_dir),
            wanted_skc=wanted_skc,
            image_sources=image_sources,
        )
        (
            workbook_path,
            region_workbook_paths,
            pdf_paths,
            national_workbook_path,
            national_pdf_path,
        ) = _write_outputs_for_export_scope(
            output_path,
            reports,
            national_report,
            images,
            period,
            export_scope,
            season_from=season_from,
            season_to=season_to,
            season_ranges=season_ranges,
            include_season_summary=include_season_summary,
            season_summary=all_product_season_summary,
            progress=progress,
            hidden_fields=normalized_hidden_fields,
        )

    _emit(progress, "报告生成完成。")
    return ReportResult(
        workbook_path=workbook_path,
        pdf_paths=pdf_paths,
        store_count=len(reports),
        period=period,
        region_workbook_paths=region_workbook_paths,
        national_workbook_path=national_workbook_path,
        national_pdf_path=national_pdf_path,
    )


def _image_sources_for_reports(
    reports: list[StoreReport],
    national_report: NationalReport,
) -> dict[str, tuple[str, ...]]:
    sources: OrderedDict[str, OrderedDict[str, None]] = OrderedDict()

    def add_record(record: ProductRecord) -> None:
        target = str(record.skc).strip()
        if not target:
            return
        bucket = sources.setdefault(target, OrderedDict())
        for source in _included_skc_values(record):
            source_skc = str(source).strip()
            if source_skc:
                bucket.setdefault(source_skc, None)

    for report in reports:
        for record in report.records:
            add_record(record)
    for record in (
        national_report.all_products
        + national_report.sold_out_products
        + national_report.return_products
    ):
        add_record(record)

    return {target: tuple(source_values) for target, source_values in sources.items()}


def _write_excel_report(
    workbook_path: Path,
    reports: list[StoreReport],
    images: dict[str, ImageAsset],
    period: str,
    season_summary: SeasonSummary | None = None,
    hidden_fields: Iterable[str] | None = None,
) -> None:
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    _style_summary_sheet(
        summary,
        reports,
        period,
        season_summary=season_summary,
        hidden_fields=hidden_fields,
    )

    used_sheet_names = {"Summary"}
    for report in reports:
        sheet_name = _unique_sheet_name(report.store, used_sheet_names)
        used_sheet_names.add(sheet_name)
        ws = wb.create_sheet(sheet_name)
        _style_store_sheet(ws, report, images, hidden_fields=hidden_fields)

    wb.save(workbook_path)


def _write_national_outputs(
    output_path: Path,
    national: NationalReport,
    images: dict[str, ImageAsset],
    period: str,
    hidden_fields: Iterable[str] | None = None,
) -> tuple[Path, Path]:
    workbook_path = output_path / f"全国商品销售分析概览_{_safe_filename(period)}.xlsx"
    pdf_path = output_path / f"全国商品销售分析概览_{_safe_filename(period)}.pdf"
    _write_national_excel_report(workbook_path, national, images, hidden_fields=hidden_fields)
    _write_national_pdf_report(pdf_path, national, images, hidden_fields=hidden_fields)
    return workbook_path, pdf_path


def _write_outputs_for_export_scope(
    output_path: Path,
    reports: list[StoreReport],
    national_report: NationalReport,
    images: dict[str, ImageAsset],
    period: str,
    export_scope: str,
    season_from: str | None = None,
    season_to: str | None = None,
    season_ranges: Iterable[SeasonRangeSpec] | None = None,
    include_season_summary: bool = True,
    season_summary: SeasonSummary | None = None,
    progress: ProgressCallback | None = None,
    hidden_fields: Iterable[str] | None = None,
) -> tuple[Path | None, list[Path], list[Path], Path | None, Path | None]:
    _validate_export_scope(export_scope)
    _clear_legacy_pdf_dir(output_path, period)

    if export_scope == EXPORT_SCOPE_NATIONAL:
        _emit(progress, "生成全国商品销售分析概览...")
        national_workbook_path, national_pdf_path = _write_national_outputs(
            output_path,
            national_report,
            images,
            period,
            hidden_fields=hidden_fields,
        )
        return None, [], [], national_workbook_path, national_pdf_path

    if export_scope == EXPORT_SCOPE_REGION:
        _emit(progress, "按区域生成 Excel 汇总...")
        region_workbook_paths, pdf_paths = _write_region_outputs(
            output_path,
            reports,
            images,
            period,
            progress=progress,
            include_store_pdfs=False,
            season_from=season_from,
            season_to=season_to,
            season_ranges=season_ranges,
            include_season_summary=include_season_summary,
            season_summary=season_summary,
            hidden_fields=hidden_fields,
        )
        return None, region_workbook_paths, pdf_paths, None, None

    _emit(progress, "按区域生成 Excel 和门店 PDF...")
    region_workbook_paths, pdf_paths = _write_region_outputs(
        output_path,
        reports,
        images,
        period,
        progress=progress,
        include_store_pdfs=True,
        season_from=season_from,
        season_to=season_to,
        season_ranges=season_ranges,
        include_season_summary=include_season_summary,
        season_summary=season_summary,
        hidden_fields=hidden_fields,
    )
    return None, region_workbook_paths, pdf_paths, None, None


def _write_national_excel_report(
    workbook_path: Path,
    national: NationalReport,
    images: dict[str, ImageAsset],
    hidden_fields: Iterable[str] | None = None,
) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "全国总览"
    _style_national_summary_sheet(ws, national)

    sold_ws = wb.create_sheet("销售>0")
    _write_product_section(
        sold_ws,
        1,
        "销售>0 商品SKC清单",
        national.sold_products,
        images,
        include_historical_sales=True,
        include_previous_sales=_has_previous_period(national.previous_period),
        hidden_fields=hidden_fields,
    )
    _style_national_product_sheet(sold_ws, national, hidden_fields=hidden_fields)

    zero_or_negative_ws = wb.create_sheet(ZERO_OR_NEGATIVE_SHEET_TITLE)
    _write_product_section(
        zero_or_negative_ws,
        1,
        ZERO_OR_NEGATIVE_SKC_TITLE,
        _national_zero_or_negative_products(national),
        images,
        include_historical_sales=True,
        include_previous_sales=_has_previous_period(national.previous_period),
        hidden_fields=hidden_fields,
    )
    _style_national_product_sheet(zero_or_negative_ws, national, hidden_fields=hidden_fields)

    sold_out_ws = wb.create_sheet("售罄SKC")
    _write_product_section(
        sold_out_ws,
        1,
        "售罄SKC 商品清单",
        national.sold_out_products,
        images,
        include_historical_sales=True,
        include_previous_sales=_has_previous_period(national.previous_period),
        hidden_fields=hidden_fields,
    )
    _style_national_product_sheet(sold_out_ws, national, hidden_fields=hidden_fields)
    wb.save(workbook_path)


def _style_national_summary_sheet(
    ws,
    national: NationalReport,
    hidden_fields: Iterable[str] | None = None,
) -> None:
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A13"
    ws["A1"] = f"全国商品销售分析概览 {national.period}"
    ws["A1"].font = Font(size=20, bold=True, color=APPLE_TEXT)
    ws.merge_cells("A1:J1")
    ws["A2"] = (
        "第一页为全国各门店销售情况总览；后续工作表按门店销售分为销售>0、销售=0或销售<0 与售罄SKC 清单。"
        + (
            f"  对比上周期 {national.previous_period}。"
            if _has_previous_period(national.previous_period)
            else ""
        )
    )
    ws["A2"].font = Font(size=10, color=APPLE_MUTED)
    ws.merge_cells("A2:J2")
    note_lines = _national_summary_note_lines()
    reconciliation_note = _national_inventory_reconciliation_note(national)
    if reconciliation_note:
        note_lines.append(reconciliation_note)
    ws["A3"] = "\n".join(note_lines)
    ws["A3"].font = Font(size=9, color=APPLE_MUTED)
    ws["A3"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A3:J3")
    ws.row_dimensions[3].height = 14 + 11 * len(note_lines)
    _write_season_summary_excel_table(
        ws,
        national.season_summary,
        start_row=1,
        start_col=12,
        include_previous_sales_comparison=_has_previous_period(national.previous_period),
    )

    kpi_items = list(national.kpis.items())
    has_previous_period = _has_previous_period(national.previous_period)
    for index, (label, value) in enumerate(kpi_items):
        row_block = index // 5
        col_block = index % 5
        start_col = 1 + col_block * 2
        label_row = 4 + row_block * 3
        value_row = 5 + row_block * 3
        label_cell = ws.cell(label_row, start_col, label)
        value_cell = ws.cell(
            value_row,
            start_col,
            _format_national_metric_value(
                national,
                label,
                value,
                hidden_fields=hidden_fields,
            ),
        )
        ws.merge_cells(start_row=label_row, start_column=start_col, end_row=label_row, end_column=start_col + 1)
        ws.merge_cells(start_row=value_row, start_column=start_col, end_row=value_row, end_column=start_col + 1)
        label_cell.font = Font(size=9, color=APPLE_MUTED)
        value_cell.font = Font(size=15, bold=True, color=APPLE_TEXT)
        for row in (label_row, value_row):
            for col in (start_col, start_col + 1):
                cell = ws.cell(row, col)
                cell.fill = PatternFill("solid", fgColor=APPLE_SOFT)
                cell.border = _light_border()
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if label == "库存":
            value_cell.font = Font(
                size=9 if has_previous_period else 10,
                bold=True,
                color=APPLE_TEXT,
            )
            ws.row_dimensions[value_row].height = 46 if has_previous_period else 34
        elif has_previous_period:
            value_cell.font = Font(size=11, bold=True, color=APPLE_TEXT)
            ws.row_dimensions[value_row].height = 34

    ws["A11"] = "库存销量按门店分布"
    ws["A11"].font = Font(size=12, bold=True, color=APPLE_TEXT)
    ws.merge_cells("A11:J11")

    headers = ["门店", "区域", "SKC数", "库存", "销售"]
    if has_previous_period:
        headers.extend(["上周期销售", "销售变化", "变化率"])
    headers.extend(["售罄率", "累销数量", "平均折扣", "已售SKC", "未售SKC"])
    _write_header_row(ws, 12, headers)
    sorted_reports = sorted(national.store_reports, key=lambda report: (-report.kpis["销售"], report.store))
    for row_number, report in enumerate(sorted_reports, start=13):
        values = [
            report.store,
            report.region,
            report.kpis["SKC数"],
            report.kpis["库存"],
            report.kpis["销售"],
        ]
        if has_previous_period:
            previous_sales = report.previous_kpis.get("销售", 0.0)
            values.extend(
                [
                    previous_sales,
                    _metric_delta(report.kpis["销售"], previous_sales),
                    _format_metric_change_rate_text("销售", report.kpis["销售"], previous_sales),
                ]
            )
        values.extend(
            [
                report.kpis["售罄率"],
                report.kpis["累销数量"],
                report.kpis["平均折扣"],
                report.kpis["已售SKC"],
                report.kpis["未售SKC"],
            ]
        )
        for col_number, value in enumerate(values, start=1):
            cell = ws.cell(row_number, col_number, value)
            cell.border = _light_border()
            cell.alignment = Alignment(horizontal="left", vertical="center")
            if col_number >= 3 and not isinstance(value, str):
                sell_through_col = headers.index("售罄率") + 1
                average_discount_col = headers.index("平均折扣") + 1
                cell.number_format = "0.00" if col_number in (sell_through_col, average_discount_col) else "0"
            _apply_sales_comparison_font_color(cell, headers[col_number - 1], value)
            _apply_sales_comparison_font_color(cell, headers[col_number - 1], value)

    other_note = _national_other_institution_note(national)
    if other_note:
        note_row = 13 + len(sorted_reports) + 1
        ws.cell(note_row, 1, other_note)
        ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=10)
        ws.cell(note_row, 1).font = Font(size=9, color=APPLE_MUTED)
        ws.cell(note_row, 1).alignment = Alignment(horizontal="left", vertical="center")

    widths = (
        [16, 14, 10, 12, 10, 12, 10, 12, 10, 12, 10, 12, 12]
        if has_previous_period
        else [16, 14, 10, 12, 10, 10, 12, 10, 12, 12]
    )
    for col, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = width


def _style_national_product_sheet(
    ws,
    national: NationalReport,
    hidden_fields: Iterable[str] | None = None,
) -> None:
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A3"
    widths = _product_section_widths(
        include_historical_sales=True,
        include_previous_sales=_has_previous_period(national.previous_period),
        hidden_fields=hidden_fields,
        size_width=28,
    )
    for col, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = width


def _write_region_outputs(
    output_path: Path,
    reports: list[StoreReport],
    images: dict[str, ImageAsset],
    period: str,
    progress: ProgressCallback | None = None,
    include_store_pdfs: bool = True,
    season_from: str | None = None,
    season_to: str | None = None,
    season_ranges: Iterable[SeasonRangeSpec] | None = None,
    include_season_summary: bool = True,
    season_summary: SeasonSummary | None = None,
    hidden_fields: Iterable[str] | None = None,
) -> tuple[list[Path], list[Path]]:
    region_groups = _group_reports_by_region(reports)
    region_workbooks: list[Path] = []
    pdf_paths: list[Path] = []

    total_reports = len(reports)
    written_reports = 0
    for region, region_reports in region_groups.items():
        region_dir = output_path / _safe_filename(region)
        region_dir.mkdir(parents=True, exist_ok=True)
        for stale_pdf in region_dir.glob("*.pdf"):
            stale_pdf.unlink()

        region_workbook = (
            region_dir
            / f"product_sales_report_{_safe_filename(region)}_{_safe_filename(period)}.xlsx"
        )
        _write_excel_report(
            region_workbook,
            region_reports,
            images,
            period,
            season_summary=(
                None
                if not include_season_summary
                else (
                    season_summary
                    if season_summary is not None
                    else build_season_summary(
                        [
                            record
                            for report in region_reports
                            for record in report.records
                        ],
                        season_from,
                        season_to,
                        season_ranges=season_ranges,
                    )
                )
            ),
            hidden_fields=hidden_fields,
        )
        region_workbooks.append(region_workbook)

        if include_store_pdfs:
            for report in region_reports:
                written_reports += 1
                _emit(progress, f"生成 PDF {written_reports}/{total_reports}: {region}/{report.store}")
                pdf_path = region_dir / f"{_safe_filename(report.store)}_{_safe_filename(period)}.pdf"
                _write_pdf_report(pdf_path, report, images, hidden_fields=hidden_fields)
                pdf_paths.append(pdf_path)

    return region_workbooks, pdf_paths


def _group_reports_by_region(reports: list[StoreReport]) -> OrderedDict[str, list[StoreReport]]:
    grouped: OrderedDict[str, list[StoreReport]] = OrderedDict()
    for report in reports:
        region = report.region or "未分区"
        grouped.setdefault(region, []).append(report)
    return grouped


def _clear_legacy_pdf_dir(output_path: Path, period: str) -> None:
    legacy_dir = output_path / f"store_pdfs_{_safe_filename(period)}"
    if not legacy_dir.exists():
        return
    for pdf_path in legacy_dir.rglob("*.pdf"):
        pdf_path.unlink()
    for directory in sorted(
        (path for path in legacy_dir.rglob("*") if path.is_dir()),
        reverse=True,
    ):
        try:
            directory.rmdir()
        except OSError:
            pass
    try:
        legacy_dir.rmdir()
    except OSError:
        pass


def _style_summary_sheet(
    ws,
    reports: list[StoreReport],
    period: str,
    season_summary: SeasonSummary | None = None,
    hidden_fields: Iterable[str] | None = None,
) -> None:
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A6"
    previous_period = _reports_previous_period(reports)
    ws["A1"] = f"Product Sales Performance Report {period}"
    ws["A1"].font = Font(size=20, bold=True, color=APPLE_TEXT)
    ws["A2"] = (
        f"生成时间 {datetime.now().strftime('%Y-%m-%d %H:%M')}"
        + (f"  |  对比上周期 {previous_period}" if _has_previous_period(previous_period) else "")
    )
    ws["A2"].font = Font(size=10, color=APPLE_MUTED)
    ws["A3"] = STORE_SKC_COUNT_NOTE
    ws["A3"].font = Font(size=9, color=APPLE_MUTED)
    ws["A3"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A3:J3")
    _write_season_summary_excel_table(
        ws,
        season_summary,
        start_row=1,
        start_col=12,
        include_previous_sales_comparison=_has_previous_period(previous_period),
    )

    ws["A4"] = "库存销量按门店分布"
    ws["A4"].font = Font(size=12, bold=True, color=APPLE_TEXT)
    ws.merge_cells("A4:J4")

    headers = [
        "门店",
        "区域",
        "SKC数",
        "库存",
        "销售",
    ]
    if _has_previous_period(previous_period):
        headers.extend(["上周期销售", "销售变化", "变化率"])
    headers.extend(["售罄率", "累销数量", "平均折扣", "已售SKC", "未售SKC"])
    _write_header_row(ws, 5, headers)

    for row_number, report in enumerate(reports, start=6):
        values = [
            report.store,
            report.region,
            report.kpis["SKC数"],
            report.kpis["库存"],
            report.kpis["销售"],
        ]
        if _has_previous_period(previous_period):
            previous_sales = report.previous_kpis.get("销售", 0.0)
            values.extend(
                [
                    previous_sales,
                    _metric_delta(report.kpis["销售"], previous_sales),
                    _format_metric_change_rate_text("销售", report.kpis["销售"], previous_sales),
                ]
            )
        values.extend(
            [
                report.kpis["售罄率"],
                report.kpis["累销数量"],
                report.kpis["平均折扣"],
                report.kpis["已售SKC"],
                report.kpis["未售SKC"],
            ]
        )
        for col_number, value in enumerate(values, start=1):
            cell = ws.cell(row_number, col_number, value)
            cell.border = _light_border()
            cell.alignment = Alignment(horizontal="left", vertical="center")
            if col_number >= 3 and not isinstance(value, str):
                sell_through_col = headers.index("售罄率") + 1
                average_discount_col = headers.index("平均折扣") + 1
                cell.number_format = "0.00" if col_number in (sell_through_col, average_discount_col) else "0"

    widths = (
        [16, 14, 10, 12, 10, 12, 10, 12, 10, 12, 10, 12, 12]
        if _has_previous_period(previous_period)
        else [16, 14, 10, 12, 10, 10, 12, 10, 12, 12]
    )
    for col, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = width

    if reports:
        chart = BarChart()
        chart.title = "门店销售对比"
        chart.y_axis.title = "销售"
        chart.x_axis.title = "门店"
        chart.height = 8
        chart.width = 16
        data = Reference(ws, min_col=5, min_row=5, max_row=min(25, len(reports) + 5))
        categories = Reference(ws, min_col=1, min_row=6, max_row=min(25, len(reports) + 5))
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(categories)
        chart.legend = None
        ws.add_chart(chart, "K5")


def _style_store_sheet(
    ws,
    report: StoreReport,
    images: dict[str, ImageAsset],
    hidden_fields: Iterable[str] | None = None,
) -> None:
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A10"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    ws["A1"] = f"{report.store} 商品销售表现分析"
    ws["A1"].font = Font(size=20, bold=True, color=APPLE_TEXT)
    ws.merge_cells("A1:J1")
    ws["A2"] = f"{_period_comparison_text(report.period, report.previous_period)}  |  区域 {report.region or '-'}"
    ws["A2"].font = Font(size=10, color=APPLE_MUTED)
    ws.merge_cells("A2:J2")

    kpi_items = list(report.kpis.items())
    has_previous_period = _has_previous_period(report.previous_period)
    for index, (label, value) in enumerate(kpi_items):
        row_block = index // 4
        col_block = index % 4
        start_col = 1 + col_block * 2
        label_row = 4 + row_block * 3
        value_row = 5 + row_block * 3
        label_cell = ws.cell(label_row, start_col, label)
        value_cell = ws.cell(
            value_row,
            start_col,
            "\n".join(
                _summary_metric_lines(
                    label,
                    value,
                    report.previous_period,
                    report.previous_kpis,
                )
            ),
        )
        ws.merge_cells(start_row=label_row, start_column=start_col, end_row=label_row, end_column=start_col + 1)
        ws.merge_cells(start_row=value_row, start_column=start_col, end_row=value_row, end_column=start_col + 1)
        label_cell.font = Font(size=9, color=APPLE_MUTED)
        value_cell.font = Font(
            size=12 if has_previous_period else 15,
            bold=True,
            color=APPLE_TEXT,
        )
        for row in (label_row, value_row):
            for col in (start_col, start_col + 1):
                cell = ws.cell(row, col)
                cell.fill = PatternFill("solid", fgColor=APPLE_SOFT)
                cell.border = _light_border()
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if has_previous_period:
            ws.row_dimensions[value_row].height = 34

    ws["A9"] = STORE_SKC_COUNT_NOTE
    ws["A9"].font = Font(size=9, color=APPLE_MUTED)
    ws["A9"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A9:J9")
    ws["A10"] = AVERAGE_DISCOUNT_NOTE
    ws["A10"].font = Font(size=9, color=APPLE_MUTED)
    ws["A10"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A10:J10")

    row = 11
    row = _write_product_section(
        ws,
        row,
        "高库存高销售商品",
        report.high_inventory_high_sales,
        images,
        include_previous_sales=_has_previous_period(report.previous_period),
        hidden_fields=hidden_fields,
    )
    row = _write_product_section(
        ws,
        row + 2,
        "高库存低销售商品",
        report.high_inventory_low_sales,
        images,
        include_previous_sales=_has_previous_period(report.previous_period),
        hidden_fields=hidden_fields,
    )
    row = _write_product_section(
        ws,
        row + 2,
        "销售>0 商品清单",
        report.all_sold_products,
        images,
        include_previous_sales=_has_previous_period(report.previous_period),
        hidden_fields=hidden_fields,
    )
    row = _write_product_section(
        ws,
        row + 2,
        ZERO_OR_NEGATIVE_SKC_TITLE,
        _store_zero_or_negative_products(report),
        images,
        include_previous_sales=_has_previous_period(report.previous_period),
        hidden_fields=hidden_fields,
    )

    widths = _product_section_widths(
        include_previous_sales=_has_previous_period(report.previous_period),
        hidden_fields=hidden_fields,
    )
    for col, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = width


def _write_product_section(
    ws,
    start_row: int,
    title: str,
    records: list[ProductRecord],
    images: dict[str, ImageAsset],
    include_historical_sales: bool = False,
    include_previous_sales: bool = False,
    hidden_fields: Iterable[str] | None = None,
) -> int:
    column_defs = _product_section_columns(
        include_historical_sales=include_historical_sales,
        include_previous_sales=include_previous_sales,
        hidden_fields=hidden_fields,
    )
    hidden_headers = _product_section_hidden_headers(hidden_fields)
    end_col = len(column_defs)
    ws.cell(start_row, 1, title).font = Font(size=14, bold=True, color=APPLE_TEXT)
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=end_col)
    logic_note = FOCUS_SECTION_LOGIC.get(title)
    if logic_note:
        note_row = start_row + 1
        ws.cell(note_row, 1, logic_note)
        ws.cell(note_row, 1).font = Font(size=9, color=APPLE_MUTED)
        ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=end_col)
        header_row = start_row + 2
    else:
        header_row = start_row + 1

    headers = [header for header, _, _ in column_defs]
    _write_header_row(ws, header_row, headers)
    hidden_columns = {
        index + 1
        for index, header in enumerate(headers)
        if header in hidden_headers
    }
    for col in hidden_columns:
        ws.cell(header_row, col).font = Font(size=10, bold=True, color="FFFFFF")

    if not records:
        ws.cell(header_row + 1, 1, "无符合条件商品")
        ws.merge_cells(
            start_row=header_row + 1,
            start_column=1,
            end_row=header_row + 1,
            end_column=end_col,
        )
        return header_row + 2

    for offset, record in enumerate(records, start=1):
        row = header_row + offset
        ws.row_dimensions[row].height = 76
        asset = images.get(record.skc)
        if asset:
            image = ExcelImage(str(asset.path))
            _resize_excel_image(image, max_width=76, max_height=72)
            ws.add_image(image, f"A{row}")

        for col, (header, _, getter) in enumerate(column_defs, start=1):
            value = getter(record) if getter is not None else None
            if col != 1:
                ws.cell(row, col, value)
            cell = ws.cell(row, col)
            cell.border = _thin_bottom_border()
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if col in hidden_columns:
                cell.font = Font(color="FFFFFF")
            if col >= 3:
                headers_lookup = {header: index + 1 for index, (header, _, _) in enumerate(column_defs)}
                percent_col = headers_lookup.get("售罄率", -1)
                if col == 4:
                    cell.number_format = "0"
                elif col in (3, percent_col):
                    cell.number_format = "0.00"
                else:
                    cell.number_format = "0"
            _apply_sales_comparison_font_color(cell, header, value)

    return header_row + len(records) + 1


def _write_pdf_report(
    pdf_path: Path,
    report: StoreReport,
    images: dict[str, ImageAsset],
    hidden_fields: Iterable[str] | None = None,
) -> None:
    _register_pdf_fonts()
    c = canvas.Canvas(str(pdf_path), pagesize=A4)
    width, height = A4

    _draw_pdf_summary_page(c, report, width, height, include_internal_note=True)
    _draw_pdf_product_pages(
        c,
        report,
        "高库存高销售商品",
        report.high_inventory_high_sales,
        images,
        width,
        height,
        include_internal_note=True,
        include_previous_sales_comparison=_has_previous_period(report.previous_period),
        hidden_fields=hidden_fields,
    )
    _draw_pdf_product_pages(
        c,
        report,
        "高库存低销售商品",
        report.high_inventory_low_sales,
        images,
        width,
        height,
        include_internal_note=True,
        include_previous_sales_comparison=_has_previous_period(report.previous_period),
        hidden_fields=hidden_fields,
    )
    _draw_pdf_product_pages(
        c,
        report,
        "销售>0 商品清单",
        report.all_sold_products,
        images,
        width,
        height,
        include_internal_note=True,
        include_previous_sales_comparison=_has_previous_period(report.previous_period),
        hidden_fields=hidden_fields,
    )
    _draw_pdf_product_pages(
        c,
        report,
        ZERO_OR_NEGATIVE_SKC_TITLE,
        _store_zero_or_negative_products(report),
        images,
        width,
        height,
        include_internal_note=True,
        include_previous_sales_comparison=_has_previous_period(report.previous_period),
        hidden_fields=hidden_fields,
    )
    c.save()


def _write_national_pdf_report(
    pdf_path: Path,
    national: NationalReport,
    images: dict[str, ImageAsset],
    hidden_fields: Iterable[str] | None = None,
) -> None:
    _register_pdf_fonts()
    c = canvas.Canvas(str(pdf_path), pagesize=A4)
    width, height = A4
    _draw_national_summary_page(c, national, width, height)
    as_store_report = _national_as_store_report(national)
    _draw_pdf_product_pages(
        c,
        as_store_report,
        "销售>0 商品SKC清单",
        national.sold_products,
        images,
        width,
        height,
        include_historical_sales=True,
        include_previous_sales_comparison=_has_previous_period(national.previous_period),
        hidden_fields=hidden_fields,
    )
    _draw_pdf_product_pages(
        c,
        as_store_report,
        ZERO_OR_NEGATIVE_SKC_TITLE,
        _national_zero_or_negative_products(national),
        images,
        width,
        height,
        include_historical_sales=True,
        include_previous_sales_comparison=_has_previous_period(national.previous_period),
        hidden_fields=hidden_fields,
    )
    _draw_pdf_product_pages(
        c,
        as_store_report,
        "售罄SKC 商品清单",
        national.sold_out_products,
        images,
        width,
        height,
        include_historical_sales=True,
        include_previous_sales_comparison=_has_previous_period(national.previous_period),
        hidden_fields=hidden_fields,
    )
    c.save()


def _national_summary_layout(
    width: float,
    height: float,
    has_previous_period: bool,
) -> dict[str, float]:
    margin = 30
    card_gap = 6
    card_width = (width - margin * 2 - card_gap * 2) / 3
    card_height = 52 if has_previous_period else 40
    card_row_gap = 5
    title_y = height - 44
    subtitle_y = height - 63
    kpi_top = subtitle_y - (13 if has_previous_period else 15)
    kpi_bottom = kpi_top - card_height - 2 * (card_height + card_row_gap)
    note_y = kpi_bottom - (15 if has_previous_period else 14)
    return {
        "margin": margin,
        "card_gap": card_gap,
        "card_width": card_width,
        "card_height": card_height,
        "card_row_gap": card_row_gap,
        "title_y": title_y,
        "subtitle_y": subtitle_y,
        "kpi_top": kpi_top,
        "kpi_bottom": kpi_bottom,
        "note_y": note_y,
        "note_line_gap": 6.0,
        "season_start_gap": 7.5,
        "store_title_gap": 10.0,
        "store_table_bottom_limit": 42.0,
    }


def _draw_national_summary_page(
    c,
    national: NationalReport,
    width: float,
    height: float,
    hidden_fields: Iterable[str] | None = None,
) -> None:
    _draw_pdf_page_background(c, width, height)
    has_previous_period = _has_previous_period(national.previous_period)
    layout = _national_summary_layout(width, height, has_previous_period)
    margin = layout["margin"]
    c.setFillColor(colors.HexColor(f"#{APPLE_TEXT}"))
    c.setFont(_pdf_font_name(), 19)
    c.drawString(margin, layout["title_y"], f"全国商品销售分析概览｜{national.period}")
    c.setFillColor(colors.HexColor(f"#{APPLE_MUTED}"))
    c.setFont(_pdf_font_name(), 8.6)
    c.drawString(
        margin,
        layout["subtitle_y"],
        "全国各门店销售情况总览，按销售数量从高到低排序。"
        + (f"  对比上周期 {national.previous_period}。" if has_previous_period else ""),
    )

    card_gap = layout["card_gap"]
    card_width = layout["card_width"]
    card_height = layout["card_height"]
    card_row_gap = layout["card_row_gap"]
    for index, (label, value) in enumerate(national.kpis.items()):
        row = index // 3
        col = index % 3
        x = margin + col * (card_width + card_gap)
        y = layout["kpi_top"] - card_height - row * (card_height + card_row_gap)
        _draw_round_rect(c, x, y, card_width, card_height)
        c.setFillColor(colors.HexColor(f"#{APPLE_MUTED}"))
        c.setFont(_pdf_font_name(), 7.2)
        c.drawString(x + 9, y + card_height - 10, label)
        c.setFillColor(colors.HexColor(f"#{APPLE_TEXT}"))
        if label == "库存":
            c.setFont(_pdf_font_name(), 8.4 if has_previous_period else 8.4)
            c.drawString(x + 9, y + (28 if has_previous_period else 17), _format_metric_value(label, value))
            c.setFillColor(colors.HexColor(f"#{APPLE_MUTED}"))
            c.setFont(_pdf_font_name(), 5.1)
            _draw_pdf_text_line(
                c,
                x + 9,
                y + (17 if has_previous_period else 5),
                _national_inventory_detail_line(national),
                font_size=4.8,
                max_width=card_width - 18,
                min_font_size=3.8,
            )
            if has_previous_period:
                _draw_pdf_text_line(
                    c,
                    x + 9,
                    y + 7,
                    _format_metric_comparison_note(
                        label,
                        value,
                        national.previous_kpis.get(label, 0.0),
                    ),
                    font_size=4.7,
                    max_width=card_width - 18,
                    min_font_size=3.7,
                )
        else:
            c.setFont(_pdf_font_name(), 9.6 if has_previous_period else 10.3)
            c.drawString(x + 9, y + (24 if has_previous_period else 10), _format_metric_value(label, value))
            if has_previous_period:
                c.setFillColor(colors.HexColor(f"#{APPLE_MUTED}"))
                _draw_pdf_text_line(
                    c,
                    x + 9,
                    y + 8,
                    _format_metric_comparison_note(
                        label,
                        value,
                        national.previous_kpis.get(label, 0.0),
                    ),
                    font_size=5.2,
                    max_width=card_width - 18,
                    min_font_size=4.2,
                )

    other_note = _national_other_institution_note(national)
    note_y = layout["note_y"]
    c.setFillColor(colors.HexColor(f"#{APPLE_MUTED}"))
    note_lines = _national_summary_note_lines()
    reconciliation_note = _national_inventory_reconciliation_note(national)
    if reconciliation_note:
        note_lines.append(reconciliation_note)
    for line_index, line in enumerate(note_lines):
        _draw_pdf_text_line(
            c,
            margin,
            note_y - line_index * layout["note_line_gap"],
            line,
            font_size=5.6,
            max_width=width - margin * 2,
            min_font_size=4.7,
        )

    table_y = _draw_pdf_season_summary_table(
        c,
        margin,
        note_y - len(note_lines) * layout["note_line_gap"] - layout["season_start_gap"],
        national.season_summary,
        width - margin * 2,
        include_previous_sales_comparison=has_previous_period,
        bottom_limit=118.0,
    )
    table_y -= layout["store_title_gap"]
    c.setFillColor(colors.HexColor(f"#{APPLE_TEXT}"))
    c.setFont(_pdf_font_name(), 9)
    c.drawString(margin, table_y, "库存销量按门店分布")
    table_y -= 5
    headers = ["门店", "区域", "SKC", "库存", "销售"]
    col_widths = [48, 58, 36, 40, 40]
    if has_previous_period:
        headers.extend(["上周期销售", "销售变化", "变化率"])
        col_widths.extend([42, 42, 54])
    headers.extend(["售罄率", "已售SKC", "未售SKC"])
    col_widths.extend([48, 52, 52])
    header_height = 11.0
    row_height = 9.5
    table_top = table_y
    header_bottom = table_top - header_height
    _draw_pdf_table_row(
        c,
        margin,
        header_bottom,
        col_widths,
        header_height,
        headers,
        font_size=6.5,
        bold=True,
        fill_color=APPLE_SOFT,
        text_color=APPLE_TEXT,
    )
    table_y = header_bottom

    sorted_reports = sorted(national.store_reports, key=lambda report: (-report.kpis["销售"], report.store))
    bottom_limit = 42 if other_note else 18
    for report in sorted_reports:
        row_bottom = table_y - row_height
        if row_bottom < bottom_limit:
            break
        values = [
            report.store,
            report.region or "-",
            f"{report.kpis['SKC数']:g}",
            f"{report.kpis['库存']:g}",
            f"{report.kpis['销售']:g}",
        ]
        if has_previous_period:
            previous_sales = report.previous_kpis.get("销售", 0.0)
            values.extend(
                [
                    f"{previous_sales:g}",
                    f"{_metric_delta(report.kpis['销售'], previous_sales):g}",
                    _format_metric_change_rate_text("销售", report.kpis["销售"], previous_sales),
                ]
            )
        values.extend(
            [
                f"{report.kpis['售罄率']:.1f}%",
                f"{report.kpis['已售SKC']:g}",
                f"{report.kpis['未售SKC']:g}",
            ]
        )
        _draw_pdf_table_row(
            c,
            margin,
            row_bottom,
            col_widths,
            row_height,
            values,
            font_size=6.0,
            bold=False,
            text_color=APPLE_TEXT,
            text_colors=_sales_comparison_text_colors(headers, values),
        )
        table_y = row_bottom

    if other_note:
        _draw_pdf_text_line(
            c,
            margin,
            32,
            other_note,
            font_size=5.8,
            max_width=width - margin * 2,
            min_font_size=4.8,
        )
    _draw_pdf_footer(c, width, "全国", national.period)


def _national_as_store_report(national: NationalReport) -> StoreReport:
    return StoreReport(
        store="全国",
        region="全国",
        period=national.period,
        records=national.sold_products + national.unsold_products + national.return_products,
        kpis=national.kpis,
        high_inventory_high_sales=national.sold_products[:20],
        high_inventory_low_sales=national.unsold_products[:20],
        all_sold_products=national.sold_products,
        all_unsold_products=national.unsold_products,
        return_products=national.return_products,
        previous_period=national.previous_period,
        previous_kpis=OrderedDict(national.previous_kpis.items()),
    )


def _store_zero_or_negative_products(report: StoreReport) -> list[ProductRecord]:
    return report.all_unsold_products + report.return_products


def _national_zero_or_negative_products(national: NationalReport) -> list[ProductRecord]:
    return national.unsold_products + national.return_products


def _store_summary_text(report: StoreReport) -> str:
    return (
        f"高库存高销售 {len(report.high_inventory_high_sales)} 款；"
        f"高库存低销售 {len(report.high_inventory_low_sales)} 款；"
        f"已售SKC {report.kpis['已售SKC']} 款；"
        f"未售SKC {report.kpis['未售SKC']} 款；"
        f"退货 {len(report.return_products)} 款。"
    )


def _draw_pdf_summary_page(
    c,
    report: StoreReport,
    width: float,
    height: float,
    include_internal_note: bool = False,
) -> None:
    _draw_pdf_page_background(c, width, height)
    margin = 32
    has_previous_period = _has_previous_period(report.previous_period)
    c.setFillColor(colors.HexColor(f"#{APPLE_TEXT}"))
    c.setFont(_pdf_font_name(), 22)
    c.drawString(margin, height - 54, f"{report.store} 商品销售表现分析")
    c.setFillColor(colors.HexColor(f"#{APPLE_MUTED}"))
    c.setFont(_pdf_font_name(), 10)
    c.drawString(
        margin,
        height - 76,
        f"{_period_comparison_text(report.period, report.previous_period)}  |  区域 {report.region or '-'}",
    )

    card_gap = 10
    card_width = (width - margin * 2 - card_gap * 2) / 3
    card_height = 76
    for index, (label, value) in enumerate(report.kpis.items()):
        row = index // 3
        col = index % 3
        x = margin + col * (card_width + card_gap)
        y = height - 175 - row * (card_height + card_gap)
        _draw_round_rect(c, x, y, card_width, card_height)
        c.setFillColor(colors.HexColor(f"#{APPLE_MUTED}"))
        c.setFont(_pdf_font_name(), 9)
        c.drawString(x + 12, y + card_height - 22, label)
        c.setFillColor(colors.HexColor(f"#{APPLE_TEXT}"))
        c.setFont(_pdf_font_name(), 16 if has_previous_period else 18)
        c.drawString(x + 12, y + (28 if has_previous_period else 22), _format_metric_value(label, value))
        if has_previous_period:
            c.setFillColor(colors.HexColor(f"#{APPLE_MUTED}"))
            _draw_pdf_text_line(
                c,
                x + 12,
                y + 11,
                _format_metric_comparison_note(
                    label,
                    value,
                    report.previous_kpis.get(label, 0.0),
                ),
                font_size=6.2,
                max_width=card_width - 24,
                min_font_size=5.2,
            )

    c.setFillColor(colors.HexColor(f"#{APPLE_MUTED}"))
    c.setFont(_pdf_font_name(), 8)
    note_y = height - 365
    count_note_lines = _wrap_text(STORE_SKC_COUNT_NOTE, max_chars=70)
    for line_index, line in enumerate(count_note_lines):
        c.drawString(margin, note_y - line_index * 10, line)
    discount_note_y = note_y - len(count_note_lines) * 10 - 4
    discount_note_lines = _wrap_text(AVERAGE_DISCOUNT_NOTE, max_chars=70)
    for line_index, line in enumerate(discount_note_lines):
        c.drawString(margin, discount_note_y - line_index * 10, line)

    summary_title_y = discount_note_y - len(discount_note_lines) * 10 - 14
    c.setFillColor(colors.HexColor(f"#{APPLE_TEXT}"))
    c.setFont(_pdf_font_name(), 14)
    c.drawString(margin, summary_title_y, "重点商品摘要")
    c.setFont(_pdf_font_name(), 10)
    c.setFillColor(colors.HexColor(f"#{APPLE_MUTED}"))
    c.drawString(
        margin,
        summary_title_y - 22,
        _store_summary_text(report),
    )
    c.setFont(_pdf_font_name(), 8)
    c.drawString(margin, summary_title_y - 39, FOCUS_SECTION_LOGIC["高库存高销售商品"])
    c.drawString(margin, summary_title_y - 53, FOCUS_SECTION_LOGIC["高库存低销售商品"])

    _draw_pdf_table(
        c,
        margin,
        summary_title_y - 105,
        [
            ("高库存高销售", report.high_inventory_high_sales[:5]),
            ("高库存低销售", report.high_inventory_low_sales[:5]),
        ],
    )
    _draw_pdf_footer(
        c,
        width,
        report.store,
        report.period,
        include_internal_note=include_internal_note,
    )


def _draw_pdf_product_pages(
    c,
    report: StoreReport,
    title: str,
    records: list[ProductRecord],
    images: dict[str, ImageAsset],
    width: float,
    height: float,
    include_historical_sales: bool = False,
    include_internal_note: bool = False,
    include_previous_sales_comparison: bool = False,
    hidden_fields: Iterable[str] | None = None,
) -> None:
    chunks = [
        records[index : index + PDF_PRODUCT_CARDS_PER_PAGE]
        for index in range(0, len(records), PDF_PRODUCT_CARDS_PER_PAGE)
    ]
    if not chunks:
        chunks = [[]]
    for index, chunk in enumerate(chunks, start=1):
        c.showPage()
        page_title = title if len(chunks) == 1 else f"{title} {index}/{len(chunks)}"
        _draw_pdf_product_page(
            c,
            report,
            page_title,
            chunk,
            images,
            width,
            height,
            include_historical_sales=include_historical_sales,
            include_internal_note=include_internal_note,
            include_previous_sales_comparison=include_previous_sales_comparison,
            hidden_fields=hidden_fields,
        )


def _draw_pdf_product_page(
    c,
    report: StoreReport,
    title: str,
    records: list[ProductRecord],
    images: dict[str, ImageAsset],
    width: float,
    height: float,
    include_historical_sales: bool = False,
    include_internal_note: bool = False,
    include_previous_sales_comparison: bool = False,
    hidden_fields: Iterable[str] | None = None,
) -> None:
    _draw_pdf_page_background(c, width, height)
    margin = 28
    c.setFillColor(colors.HexColor(f"#{APPLE_TEXT}"))
    c.setFont(_pdf_font_name(), 18)
    c.drawString(margin, height - 42, f"{report.store} | {title}")
    c.setFillColor(colors.HexColor(f"#{APPLE_MUTED}"))
    c.setFont(_pdf_font_name(), 9)
    c.drawString(margin, height - 60, _period_comparison_text(report.period, report.previous_period))
    base_title = re.sub(r"\s+\d+/\d+$", "", title)
    logic_note = FOCUS_SECTION_LOGIC.get(base_title)
    top_y = height - 88
    if logic_note:
        c.setFont(_pdf_font_name(), 8)
        c.drawString(margin, height - 76, logic_note)
        top_y = height - 104

    columns = 3
    rows = 4
    gap = 10
    card_width = (width - margin * 2 - gap * (columns - 1)) / columns
    card_height = (height - 100 - 34 - gap * (rows - 1)) / rows

    for index, record in enumerate(records[: columns * rows]):
        row = index // columns
        col = index % columns
        x = margin + col * (card_width + gap)
        y = top_y - (row + 1) * card_height - row * gap
        _draw_pdf_product_card(
            c,
            x,
            y,
            card_width,
            card_height,
            record,
            images.get(record.skc),
            include_historical_sales=include_historical_sales,
            include_previous_sales_comparison=include_previous_sales_comparison,
            hidden_fields=hidden_fields,
        )

    if not records:
        c.setFillColor(colors.HexColor(f"#{APPLE_MUTED}"))
        c.setFont(_pdf_font_name(), 12)
        c.drawString(margin, height - 140, "无符合条件商品")

    _draw_pdf_footer(
        c,
        width,
        report.store,
        report.period,
        include_internal_note=include_internal_note,
    )


def _draw_pdf_product_card(
    c,
    x: float,
    y: float,
    width: float,
    height: float,
    record: ProductRecord,
    asset: ImageAsset | None,
    include_historical_sales: bool = False,
    include_previous_sales_comparison: bool = False,
    hidden_fields: Iterable[str] | None = None,
) -> None:
    _draw_round_rect(c, x, y, width, height)
    layout = _product_card_layout(x, y, width, height)

    if asset:
        _draw_pdf_image(
            c,
            asset,
            layout["image_x"],
            layout["image_y"],
            layout["image_width"],
            layout["image_height"],
        )

    tags = _product_card_tags(record)
    if tags:
        tag_font_size = 6.8
        c.setFont(_pdf_font_name(), tag_font_size)
        tag_height = 13
        tag_y = y + height - layout["padding"] - tag_height
        tag_right = layout["image_right"]
        for tag in reversed(tags):
            tag_width = c.stringWidth(tag.label, _pdf_font_name(), tag_font_size) + 10
            tag_x = tag_right - tag_width
            c.setFillColor(colors.HexColor(f"#{tag.color}"))
            c.roundRect(tag_x, tag_y, tag_width, tag_height, 4, fill=True, stroke=False)
            c.setFillColor(colors.white)
            c.drawString(tag_x + 5, tag_y + 4, tag.label)
            tag_right = tag_x - 3

    text_y = layout["text_y"]
    c.setFillColor(colors.HexColor(f"#{APPLE_TEXT}"))
    _draw_pdf_text_line(
        c,
        layout["text_x"],
        text_y,
        record.skc,
        font_size=8.0,
        max_width=layout["text_width"],
        char_space=0.0,
    )
    c.setFillColor(colors.HexColor(f"#{APPLE_MUTED}"))
    _draw_pdf_text_line(
        c,
        layout["text_x"],
        text_y - 14,
        f"价格 {record.price:.0f}  折扣 {_display_discount(record)}",
        font_size=7.6,
        max_width=layout["text_width"],
    )
    detail_font_size = 6.8 if include_historical_sales else 7.6
    c.setFont(_pdf_font_name(), detail_font_size)
    max_chars = max(18, int(layout["text_width"] / (detail_font_size * 0.72)))
    for line_index, runs in enumerate(
        _product_card_detail_line_runs(
            record,
            include_historical_sales,
            include_previous_sales_comparison=include_previous_sales_comparison,
            max_chars=max_chars,
            hidden_fields=hidden_fields,
        )
    ):
        _draw_pdf_text_runs(
            c,
            layout["text_x"],
            text_y - 28 - line_index * 9.2,
            runs,
            font_size=detail_font_size,
            max_width=layout["text_width"],
        )


def _draw_pdf_season_summary_table(
    c,
    x: float,
    y: float,
    summary: SeasonSummary | None,
    max_width: float,
    include_previous_sales_comparison: bool = False,
    hidden_fields: Iterable[str] | None = None,
    bottom_limit: float = 112.0,
) -> float:
    if summary is None:
        return y
    hidden = _normalize_hidden_fields(hidden_fields)
    c.setFillColor(colors.HexColor(f"#{APPLE_TEXT}"))
    c.setFont(_pdf_font_name(), 9)
    c.drawString(x, y, "库存销量按季节分布")
    y -= 5
    headers = ["季号", "SKC", "库存", "销售"]
    ratios = [0.145, 0.08, 0.095, 0.095]
    if include_previous_sales_comparison:
        headers.extend(["上周期销售", "销售变化", "变化率"])
        ratios.extend([0.105, 0.105, 0.13])
    headers.extend(["历史累计销量", "折扣", "售罄率", "历史累计售罄率"])
    ratios.extend([0.165, 0.095, 0.105, 0.17])
    if HIDE_FIELD_HISTORICAL_SALES in hidden:
        for header in ("历史累计售罄率", "历史累计销量"):
            remove_index = headers.index(header)
            headers.pop(remove_index)
            ratios.pop(remove_index)
    scale = max_width / sum(max_width * ratio for ratio in ratios)
    col_widths = [max_width * ratio * scale for ratio in ratios]
    header_height = 12.0
    row_height = 10.6
    header_bottom = y - header_height
    _draw_pdf_table_row(
        c,
        x,
        header_bottom,
        col_widths,
        header_height,
        headers,
        font_size=5.8,
        bold=True,
        fill_color=APPLE_SOFT,
        text_color=APPLE_TEXT,
    )
    y = header_bottom

    rows = _season_summary_display_rows(summary)
    for row in rows:
        row_bottom = y - row_height
        if row_bottom < bottom_limit:
            break
        values = [
            row.label,
            f"{row.skc_count:g}",
            f"{row.inventory:g}",
            f"{row.sales:g}",
        ]
        if include_previous_sales_comparison:
            values.extend(
                [
                    f"{row.previous_sales:g}",
                    f"{_metric_delta(row.sales, row.previous_sales):g}",
                    _format_metric_change_rate_text("销售", row.sales, row.previous_sales),
                ]
            )
        values.extend(
            [
                f"{row.historical_cumulative_sales:g}",
                _format_season_discount_percent(row.discount),
                f"{row.sell_through:.1f}%",
                f"{row.historical_sell_through:.1f}%",
            ]
        )
        if HIDE_FIELD_HISTORICAL_SALES in hidden:
            for index in (len(values) - 1, len(values) - 4):
                values.pop(index)
        _draw_pdf_table_row(
            c,
            x,
            row_bottom,
            col_widths,
            row_height,
            values,
            font_size=6.0 if row.is_total else 5.8,
            bold=row.is_total,
            fill_color="FAFAFA" if row.is_total else None,
            text_color=APPLE_TEXT if row.is_total else APPLE_MUTED,
            text_colors=_sales_comparison_text_colors(headers, values),
        )
        y = row_bottom
    return y


def _product_card_layout(
    x: float,
    y: float,
    width: float,
    height: float,
) -> dict[str, float]:
    padding = 10.0
    image_height = max(66.0, min(74.0, height * 0.42))
    image_x = x + padding
    image_y = y + height - image_height - padding
    image_width = width - padding * 2
    text_x = x + padding
    text_y = image_y - 10
    text_width = width - padding * 2
    return {
        "padding": padding,
        "image_x": image_x,
        "image_y": image_y,
        "image_width": image_width,
        "image_height": image_height,
        "image_right": image_x + image_width,
        "text_x": text_x,
        "text_y": text_y,
        "text_width": text_width,
        "text_right": text_x + text_width,
    }


def _draw_pdf_text_line(
    c,
    x: float,
    y: float,
    text: str,
    font_size: float,
    max_width: float,
    char_space: float = 0.0,
    min_font_size: float = 5.8,
) -> None:
    active_size = font_size
    while active_size > min_font_size:
        if c.stringWidth(text, _pdf_font_name(), active_size) <= max_width:
            break
        active_size -= 0.2
    _draw_latin_text(c, x, y, text, font_size=active_size, char_space=char_space)


def _draw_pdf_text_runs(
    c,
    x: float,
    y: float,
    runs: list[ProductCardTextRun],
    font_size: float,
    max_width: float,
    char_space: float = 0.0,
    min_font_size: float = 5.8,
    visible_color: str = APPLE_MUTED,
) -> None:
    text = "".join(run.text for run in runs)
    active_size = font_size
    while active_size > min_font_size:
        if c.stringWidth(text, _pdf_font_name(), active_size) <= max_width:
            break
        active_size -= 0.2

    cursor = x
    for run in runs:
        run_color = run.color or visible_color
        fill_color = colors.white if run.hidden else colors.HexColor(f"#{run_color}")
        c.setFillColor(fill_color)
        _draw_latin_text(
            c,
            cursor,
            y,
            run.text,
            font_size=active_size,
            char_space=char_space,
            fill_color=fill_color,
        )
        cursor += c.stringWidth(run.text, _pdf_font_name(), active_size)


def _draw_pdf_table_row(
    c,
    x: float,
    y: float,
    col_widths: list[float],
    height: float,
    values: list[str],
    font_size: float,
    bold: bool = False,
    fill_color: str | None = None,
    text_color: str = APPLE_TEXT,
    text_colors: list[str | None] | None = None,
) -> None:
    cursor = x
    c.setStrokeColor(colors.HexColor(f"#{APPLE_LINE}"))
    c.setLineWidth(0.35)
    for index, (width, value) in enumerate(zip(col_widths, values)):
        if fill_color:
            c.setFillColor(colors.HexColor(f"#{fill_color}"))
            c.rect(cursor, y, width, height, fill=True, stroke=True)
        else:
            c.rect(cursor, y, width, height, fill=False, stroke=True)
        active_text_color = (
            text_colors[index]
            if text_colors is not None and index < len(text_colors) and text_colors[index]
            else text_color
        )
        c.setFillColor(colors.HexColor(f"#{active_text_color}"))
        text_y = y + max(2.0, (height - font_size) / 2)
        _draw_pdf_text_line(
            c,
            cursor + 2.4,
            text_y,
            str(value),
            font_size=font_size,
            max_width=max(8, width - 4.8),
            min_font_size=4.2,
        )
        if bold:
            _draw_pdf_text_line(
                c,
                cursor + 2.58,
                text_y,
                str(value),
                font_size=font_size,
                max_width=max(8, width - 4.8),
                min_font_size=4.2,
            )
        cursor += width


def _draw_pdf_table(c, x: float, y: float, sections: list[tuple[str, list[ProductRecord]]]) -> None:
    current_y = y
    for title, records in sections:
        c.setFillColor(colors.HexColor(f"#{APPLE_TEXT}"))
        c.setFont(_pdf_font_name(), 11)
        c.drawString(x, current_y, title)
        current_y -= 20
        c.setFillColor(colors.HexColor(f"#{APPLE_MUTED}"))
        c.setFont(_pdf_font_name(), 8)
        c.drawString(x, current_y, "SKC")
        c.drawString(x + 150, current_y, "门店库存")
        c.drawString(x + 220, current_y, "总销售")
        current_y -= 14
        for record in records:
            c.setFillColor(colors.HexColor(f"#{APPLE_TEXT}"))
            c.drawString(x, current_y, _truncate(record.skc, 28))
            c.drawRightString(x + 180, current_y, f"{record.inventory:g}")
            c.drawRightString(x + 260, current_y, f"{record.sales:g}")
            current_y -= 14
        current_y -= 20


def _image_targets_for_skc(
    picture_skc: str,
    wanted_skc: set[str] | None,
    wanted_by_key: dict[str, list[str]],
    wanted_by_source: dict[str, list[str]] | None = None,
) -> list[tuple[str, int]]:
    if wanted_skc is None:
        return [(picture_skc, 2)]

    targets: list[tuple[str, int]] = []
    seen: set[str] = set()
    for target in (wanted_by_source or {}).get(picture_skc, []):
        if target not in seen:
            targets.append((target, 2))
            seen.add(target)
    if picture_skc in wanted_skc:
        targets.append((picture_skc, 2))
        seen.add(picture_skc)
    for target in wanted_by_key.get(skc_image_key(picture_skc), []):
        if target not in seen:
            targets.append((target, 1))
            seen.add(target)
    return targets


def _canonical_store(store: str) -> str:
    return STORE_ALIASES.get(store, store)


def _is_excluded_store(store: str) -> bool:
    return store in EXCLUDED_STORES


def _with_store(record: ProductRecord, store: str) -> ProductRecord:
    if record.store == store:
        return record
    return replace(record, store=store)


def _with_historical_cumulative_sales(record: ProductRecord, value: float) -> ProductRecord:
    if record.historical_cumulative_sales == value:
        return record
    return replace(record, historical_cumulative_sales=value)


def _with_warehouse_inventory(record: ProductRecord, value: float) -> ProductRecord:
    value = _to_float(value)
    if record.warehouse_inventory == value:
        return record
    return replace(record, warehouse_inventory=value)


def _with_other_inventory(record: ProductRecord, value: float) -> ProductRecord:
    value = _to_float(value)
    if record.other_inventory == value:
        return record
    return replace(record, other_inventory=value)


def _with_previous_sales(record: ProductRecord, value: float) -> ProductRecord:
    value = _to_float(value)
    if record.previous_sales == value:
        return record
    return replace(record, previous_sales=value)


def _with_discount(record: ProductRecord, value: float) -> ProductRecord:
    if record.discount == value:
        return record
    return replace(record, discount=value)


def _with_all_product_metric(
    record: ProductRecord,
    metric: AllProductMetric,
) -> ProductRecord:
    is_kids = _is_kids_group(metric.group)
    is_ip = _is_ip_group(metric.group)
    is_dellalo = _is_dellalo_group(metric.group)
    metric_price = _to_float(metric.price)
    return replace(
        record,
        price=metric_price if metric_price > 0 else record.price,
        discount=metric.discount,
        is_kids=is_kids,
        is_ip=is_ip,
        is_dellalo=is_dellalo,
        size_inventory=record.kids_size_inventory if is_kids else record.size_inventory,
        metric_season=metric.season,
        season_metrics=(
            _season_metric_item(
                record,
                season=metric.season,
                product_key=record.skc,
                discount=metric.discount,
                price=metric_price if metric_price > 0 else record.price,
                historical_cumulative_sales=metric.historical_cumulative_sales,
                historical_key=record.skc,
            ),
        ),
    )


def _is_kids_group(group: str) -> bool:
    return "KIDS" in str(group).upper()


def _is_ip_group(group: str) -> bool:
    return "IP" in str(group).upper()


def _is_dellalo_group(group: str) -> bool:
    normalized = re.sub(r"[^A-Z]", "", str(group).upper())
    return "DELLALO" in normalized or "DELLLALO" in normalized


def _build_all_product_metric_lookup(
    metrics: dict[str, AllProductMetric],
) -> tuple[dict[str, AllProductMetric], dict[str, AllProductMetric]]:
    by_style_color: dict[str, AllProductMetric] = {}
    for skc, metric in metrics.items():
        by_style_color.setdefault(skc_image_key(skc), metric)
    return metrics, by_style_color


def _all_product_metric_for_skc(
    skc: str,
    lookup: tuple[dict[str, AllProductMetric], dict[str, AllProductMetric]],
) -> AllProductMetric | None:
    exact, by_style_color = lookup
    if skc in exact:
        return exact[skc]
    return by_style_color.get(skc_image_key(skc))


def _build_historical_sales_lookup(
    historical_sales: dict[str, float] | None,
) -> tuple[dict[str, float], dict[str, float]]:
    exact = historical_sales or {}
    by_style_color: dict[str, float] = {}
    for skc, value in exact.items():
        by_style_color[skc_image_key(skc)] = by_style_color.get(skc_image_key(skc), 0.0) + value
    return exact, by_style_color


def _historical_sales_for_skc(
    skc: str,
    lookup: tuple[dict[str, float], dict[str, float]],
) -> float:
    exact, by_style_color = lookup
    if skc in exact:
        return exact[skc]
    return by_style_color.get(skc_image_key(skc), 0.0)


def _build_inventory_lookup(
    inventory_by_skc: dict[str, float] | None,
) -> tuple[dict[str, float], dict[str, float]]:
    exact = {
        str(skc).strip(): _to_float(value)
        for skc, value in (inventory_by_skc or {}).items()
        if str(skc).strip()
    }
    by_style_color: dict[str, float] = {}
    for skc, value in exact.items():
        style_color = skc_image_key(skc)
        by_style_color[style_color] = by_style_color.get(style_color, 0.0) + value
    return exact, by_style_color


def _inventory_for_record(
    record: ProductRecord,
    lookup: tuple[dict[str, float], dict[str, float]],
) -> float:
    exact, by_style_color = lookup
    if record.skc in exact:
        return exact[record.skc]

    total = 0.0
    seen_style_colors: set[str] = set()
    for skc in _included_skc_values(record):
        if skc in exact:
            total += exact[skc]
            continue
        style_color = skc_image_key(skc)
        if style_color in seen_style_colors:
            continue
        seen_style_colors.add(style_color)
        total += by_style_color.get(style_color, 0.0)
    if total:
        return total
    return by_style_color.get(skc_image_key(record.skc), 0.0)


def _merge_style_color_records(
    style_color: str,
    records: list[ProductRecord],
    metrics: dict[str, AllProductMetric],
) -> ProductRecord:
    first = records[0]
    inventory = sum(record.inventory for record in records)
    sales = sum(record.sales for record in records)
    actual_inventory = sum(record.actual_inventory for record in records)
    cumulative_sales = sum(record.cumulative_sales for record in records)
    price_weight = sum(record.price * record.inventory for record in records)
    merged_price = price_weight / inventory if inventory else first.price
    size_totals: OrderedDict[str, float] = OrderedDict()
    kids_size_totals: OrderedDict[str, float] = OrderedDict()
    included_skc: OrderedDict[str, None] = OrderedDict()
    season_codes: OrderedDict[str, None] = OrderedDict()
    season_metrics: list[SeasonMetricItem] = []
    metric_seasons: OrderedDict[str, None] = OrderedDict()
    for record in records:
        for skc in _included_skc_values(record):
            included_skc.setdefault(skc, None)
            season_code = skc_season_code(skc)
            if season_code:
                season_codes.setdefault(season_code, None)
        for season_code in record.season_codes:
            if season_code:
                season_codes.setdefault(season_code, None)
        for item in _record_season_metric_items(record):
            if item.season:
                season_metrics.append(
                    replace(item, product_key=style_color)
                )
                metric_seasons.setdefault(item.season, None)
        for label, qty in record.size_inventory:
            size_totals[label] = size_totals.get(label, 0.0) + qty
        for label, qty in record.kids_size_inventory:
            kids_size_totals[label] = kids_size_totals.get(label, 0.0) + qty

    discount_values = _style_color_discount_values(
        style_color,
        records,
        metrics,
    )
    discount = _weighted_average_discount_from_record_list(records, exclude_defects=True)

    return ProductRecord(
        skc=style_color,
        store=first.store,
        region=first.region,
        price=merged_price,
        discount=discount,
        season=", ".join(season_codes) or first.season,
        category=first.category,
        inventory=inventory,
        sales=sales,
        sell_through=_safe_percent(sales, sales + inventory),
        actual_inventory=actual_inventory,
        cumulative_sales=cumulative_sales,
        purchase_sales_rate=_safe_percent(cumulative_sales, cumulative_sales + inventory),
        size_inventory=tuple((label, qty) for label, qty in size_totals.items() if qty > 0),
        historical_cumulative_sales=sum(record.historical_cumulative_sales for record in records),
        included_skc=tuple(included_skc),
        season_codes=tuple(season_codes),
        discount_label=_format_discount_label(discount_values),
        kids_size_inventory=tuple((label, qty) for label, qty in kids_size_totals.items() if qty > 0),
        is_kids=any(record.is_kids for record in records),
        metric_season=", ".join(metric_seasons) or first.metric_season,
        season_metrics=tuple(season_metrics),
        is_ip=any(record.is_ip for record in records),
        is_dellalo=any(record.is_dellalo for record in records),
        custom_tag_label=_merge_custom_tag_labels(record.custom_tag_label for record in records),
        warehouse_inventory=sum(record.warehouse_inventory for record in records),
        other_inventory=sum(record.other_inventory for record in records),
        previous_sales=sum(record.previous_sales for record in records),
    )


def _style_color_discount_values(
    style_color: str,
    records: list[ProductRecord],
    metrics: dict[str, AllProductMetric],
) -> list[float]:
    values: list[float] = []
    if metrics:
        for skc, metric in metrics.items():
            if skc_image_key(skc) == style_color and not is_defect_skc(skc):
                values.append(metric.discount)
    if not values:
        values = [
            record.discount
            for record in records
            if not is_defect_skc(record.skc)
        ]
    if not values:
        values = [record.discount for record in records]
    return _unique_float_values(_discount_values_for_average(values))


def _unique_float_values(values: Iterable[float]) -> list[float]:
    unique: OrderedDict[float, None] = OrderedDict()
    for value in values:
        unique.setdefault(_to_float(value), None)
    return list(unique)


def _format_discount_label(values: Iterable[float]) -> str:
    return ", ".join(_format_discount_value(value) for value in values)


def _format_discount_value(value: float) -> str:
    number = _to_float(value)
    return f"{number:.0f}"


def _included_skc_values(record: ProductRecord) -> tuple[str, ...]:
    return record.included_skc or (record.skc,)


def _merge_product_records(left: ProductRecord, right: ProductRecord) -> ProductRecord:
    inventory = left.inventory + right.inventory
    sales = left.sales + right.sales
    actual_inventory = left.actual_inventory + right.actual_inventory
    cumulative_sales = left.cumulative_sales + right.cumulative_sales
    price_weight = (left.price * left.inventory) + (right.price * right.inventory)
    merged_price = price_weight / inventory if inventory else (left.price or right.price)
    size_totals: OrderedDict[str, float] = OrderedDict()
    for label, qty in left.size_inventory + right.size_inventory:
        size_totals[label] = size_totals.get(label, 0.0) + qty
    kids_size_totals: OrderedDict[str, float] = OrderedDict()
    for label, qty in left.kids_size_inventory + right.kids_size_inventory:
        kids_size_totals[label] = kids_size_totals.get(label, 0.0) + qty
    included_skc: OrderedDict[str, None] = OrderedDict()
    source_included_skc = left.included_skc + right.included_skc
    for skc in source_included_skc:
        included_skc.setdefault(skc, None)
    season_codes: OrderedDict[str, None] = OrderedDict()
    for season_code in left.season_codes + right.season_codes:
        if season_code:
            season_codes.setdefault(season_code, None)
    if source_included_skc and not season_codes:
        for skc in included_skc:
            season_code = skc_season_code(skc)
            if season_code:
                season_codes.setdefault(season_code, None)
    season_metrics = _record_season_metric_items(left) + _record_season_metric_items(right)

    return ProductRecord(
        skc=left.skc,
        store=left.store,
        region=left.region or right.region,
        price=merged_price,
        discount=_weighted_average_discount_from_records((left, right)),
        season=", ".join(season_codes) if season_codes else left.season or right.season,
        category=left.category or right.category,
        inventory=inventory,
        sales=sales,
        sell_through=_safe_percent(sales, sales + inventory),
        actual_inventory=actual_inventory,
        cumulative_sales=cumulative_sales,
        purchase_sales_rate=_safe_percent(cumulative_sales, cumulative_sales + inventory),
        size_inventory=tuple((label, qty) for label, qty in size_totals.items() if qty > 0),
        historical_cumulative_sales=max(
            left.historical_cumulative_sales,
            right.historical_cumulative_sales,
        ),
        included_skc=tuple(included_skc),
        season_codes=tuple(season_codes),
        discount_label=_merge_discount_labels(left.discount_label, right.discount_label),
        kids_size_inventory=tuple((label, qty) for label, qty in kids_size_totals.items() if qty > 0),
        is_kids=left.is_kids or right.is_kids,
        metric_season=_join_metric_seasons(season_metrics) or left.metric_season or right.metric_season,
        season_metrics=season_metrics,
        is_ip=left.is_ip or right.is_ip,
        is_dellalo=left.is_dellalo or right.is_dellalo,
        custom_tag_label=_merge_custom_tag_labels(
            (left.custom_tag_label, right.custom_tag_label)
        ),
        warehouse_inventory=left.warehouse_inventory + right.warehouse_inventory,
        other_inventory=left.other_inventory + right.other_inventory,
        previous_sales=left.previous_sales + right.previous_sales,
    )


def _merge_discount_labels(left: str, right: str) -> str:
    labels: OrderedDict[str, None] = OrderedDict()
    for value in (left, right):
        for part in str(value).split(","):
            label = part.strip()
            if label:
                labels.setdefault(label, None)
    return ", ".join(labels)


def _merge_custom_tag_labels(values: Iterable[str]) -> str:
    labels: OrderedDict[str, None] = OrderedDict()
    for value in values:
        label = str(value).strip()
        if label:
            labels.setdefault(label, None)
    return ", ".join(labels)


def _read_size_headers(sheet) -> dict[int, str]:
    headers: dict[int, str] = {}
    for col in range(20, sheet.ncols, 2):
        if str(sheet.cell_value(6, col)).strip() != "库存":
            continue
        candidates = [str(sheet.cell_value(row, col)).strip() for row in range(0, 6)]
        headers[col] = _choose_size_label(candidates)
    return headers


def _read_kids_size_headers(sheet) -> dict[int, str]:
    headers: dict[int, str] = {}
    for col in range(20, sheet.ncols, 2):
        if str(sheet.cell_value(6, col)).strip() != "库存":
            continue
        label = str(sheet.cell_value(5, col)).strip()
        if label in {"6", "8", "10"}:
            headers[col] = label
    return headers


def _find_header_row(sheet, first_header: str, max_rows: int = 15) -> int | None:
    for row_index in range(min(max_rows, sheet.nrows)):
        if str(sheet.cell_value(row_index, 0)).strip() == first_header:
            return row_index
    return None


def _read_size_inventory(
    sheet, row_index: int, size_headers: dict[int, str]
) -> tuple[tuple[str, float], ...]:
    sizes: list[tuple[str, float]] = []
    for col, label in size_headers.items():
        qty = _to_float(sheet.cell_value(row_index, col))
        if qty > 0:
            sizes.append((label, qty))
    return tuple(sizes)


def _choose_size_label(candidates: list[str]) -> str:
    row_2 = candidates[1] if len(candidates) > 1 else ""
    row_4 = candidates[3] if len(candidates) > 3 else ""
    if row_2 and row_4 and row_2 != row_4:
        return f"{row_2} {row_4}"
    if row_2 or row_4:
        return row_2 or row_4
    for index in (1, 2, 4, 5, 0):
        if index < len(candidates) and candidates[index]:
            return candidates[index]
    return "-"


def _read_skc_rows(skc_path: Path) -> dict[int, str]:
    wb = openpyxl.load_workbook(skc_path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    row_to_skc: dict[int, str] = {}
    for row in ws.iter_rows(min_row=2, min_col=1, max_col=1):
        value = row[0].value
        if value is None:
            continue
        skc = str(value).strip()
        if skc:
            row_to_skc[row[0].row] = skc
    wb.close()
    return row_to_skc


def _read_skc_filter_xlsx(path: Path) -> set[str]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    values: set[str] = set()
    for row in ws.iter_rows(min_row=1, min_col=1, max_col=1):
        value = row[0].value
        if value is None:
            continue
        skc = str(value).strip()
        if not skc or (row[0].row == 1 and "SKC" in skc.upper()):
            continue
        values.add(skc)
    wb.close()
    return values


def _read_skc_filter_xls(path: Path) -> set[str]:
    workbook = xlrd.open_workbook(str(path), on_demand=True)
    sheet = workbook.sheet_by_index(0)
    values: set[str] = set()
    for row_index in range(sheet.nrows):
        value = sheet.cell_value(row_index, 0)
        skc = str(value).strip()
        if not skc or (row_index == 0 and "SKC" in skc.upper()):
            continue
        values.add(skc)
    return values


def _read_style_color_tag_xlsx(path: Path) -> dict[str, str]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    values: dict[str, str] = {}
    for row in ws.iter_rows(min_row=1, min_col=1, max_col=2):
        raw = "" if row[0].value is None else str(row[0].value).strip()
        label = "" if row[1].value is None else str(row[1].value).strip()
        if not raw or (row[0].row == 1 and _is_style_color_tag_header(raw)):
            continue
        key = _style_color_tag_key(raw)
        if key and label:
            values[key] = _merge_custom_tag_labels((values.get(key, ""), label))
    wb.close()
    return values


def _read_style_color_tag_xls(path: Path) -> dict[str, str]:
    workbook = xlrd.open_workbook(str(path), on_demand=True)
    sheet = workbook.sheet_by_index(0)
    values: dict[str, str] = {}
    for row_index in range(sheet.nrows):
        raw = str(sheet.cell_value(row_index, 0)).strip()
        label = str(sheet.cell_value(row_index, 1)).strip() if sheet.ncols > 1 else ""
        if not raw or (row_index == 0 and _is_style_color_tag_header(raw)):
            continue
        key = _style_color_tag_key(raw)
        if key and label:
            values[key] = _merge_custom_tag_labels((values.get(key, ""), label))
    return values


def _is_style_color_tag_header(value: str) -> bool:
    normalized = re.sub(r"\s+", "", str(value).strip()).upper()
    return (
        "款号" in normalized
        or "颜色" in normalized
        or normalized in {"STYLECOLOR", "STYLE_COLOR", "SKC"}
    )


def _style_color_tag_key(value: str) -> str:
    cleaned = re.sub(r"[\s_-]+", "", str(value).strip())
    if not cleaned or _is_style_color_tag_header(cleaned):
        return ""
    return skc_image_key(cleaned)


def _record_matches_style_color_tag(
    record: ProductRecord,
    style_colors: set[str],
) -> bool:
    if skc_image_key(record.skc) in style_colors:
        return True
    return any(skc_image_key(skc) in style_colors for skc in _included_skc_values(record))


def _first_sheet_xml_path(archive: zipfile.ZipFile) -> str:
    try:
        workbook_root = ET.fromstring(archive.read("xl/workbook.xml"))
        workbook_rels = _read_relationships(archive, "xl/_rels/workbook.xml.rels")
        sheet = workbook_root.find(f".//{{{SPREADSHEET_NS}}}sheet")
        if sheet is not None:
            rel_id = sheet.attrib.get(f"{{{OFFICE_REL_NS}}}id")
            if rel_id and rel_id in workbook_rels:
                target, _ = workbook_rels[rel_id]
                return _resolve_relationship_target("xl/workbook.xml", target)
    except Exception:
        pass
    return "xl/worksheets/sheet1.xml"


def _read_relationships(
    archive: zipfile.ZipFile, rels_path: str
) -> dict[str, tuple[str, str]]:
    if rels_path not in archive.namelist():
        return {}
    root = ET.fromstring(archive.read(rels_path))
    relationships: dict[str, tuple[str, str]] = {}
    for element in root:
        if element.tag != f"{{{REL_NS}}}Relationship":
            continue
        relationships[element.attrib["Id"]] = (
            element.attrib.get("Target", ""),
            element.attrib.get("Type", ""),
        )
    return relationships


def _relationship_path_for_xml(xml_path: str) -> str:
    directory = posixpath.dirname(xml_path)
    name = posixpath.basename(xml_path)
    return posixpath.join(directory, "_rels", f"{name}.rels")


def _resolve_relationship_target(base_xml_path: str, target: str) -> str:
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    return posixpath.normpath(posixpath.join(posixpath.dirname(base_xml_path), target))


def _write_thumbnail(skc: str, image_bytes: bytes, cache_dir: Path) -> ImageAsset | None:
    try:
        with PILImage.open(io.BytesIO(image_bytes)) as image:
            image = ImageOps.exif_transpose(image)
            if image.mode in {"RGBA", "LA"}:
                background = PILImage.new("RGB", image.size, "white")
                background.paste(image, mask=image.getchannel("A"))
                image = background
            else:
                image = image.convert("RGB")
            image.thumbnail((220, 260), PILImage.Resampling.LANCZOS)
            filename = f"{_safe_filename(skc)}.png"
            output_path = cache_dir / filename
            image.save(output_path, "PNG", optimize=True)
            return ImageAsset(skc=skc, path=output_path, width=image.width, height=image.height)
    except Exception:
        return None


def _resize_excel_image(image: ExcelImage, max_width: int, max_height: int) -> None:
    ratio = min(max_width / image.width, max_height / image.height, 1)
    image.width = math.floor(image.width * ratio)
    image.height = math.floor(image.height * ratio)


def _draw_pdf_image(
    c,
    asset: ImageAsset,
    x: float,
    y: float,
    max_width: float,
    max_height: float,
) -> None:
    ratio = min(max_width / asset.width, max_height / asset.height)
    width = asset.width * ratio
    height = asset.height * ratio
    c.drawImage(
        ImageReader(str(asset.path)),
        x + (max_width - width) / 2,
        y + (max_height - height) / 2,
        width=width,
        height=height,
        mask="auto",
    )


def _draw_latin_text(
    c,
    x: float,
    y: float,
    text: str,
    font_size: float,
    char_space: float = 0.0,
    fill_color=None,
) -> None:
    text_object = c.beginText(x, y)
    text_object.setFont(_pdf_font_name(), font_size)
    text_object.setCharSpace(char_space)
    if fill_color is not None:
        text_object.setFillColor(fill_color)
    text_object.textLine(text)
    c.drawText(text_object)


def _draw_pdf_page_background(c, width: float, height: float) -> None:
    c.saveState()
    c.setFillColor(colors.white)
    c.rect(0, 0, width, height, fill=True, stroke=False)
    c.restoreState()


def _draw_round_rect(c, x: float, y: float, width: float, height: float) -> None:
    c.setStrokeColor(colors.HexColor(f"#{APPLE_LINE}"))
    c.setFillColor(colors.white)
    c.roundRect(x, y, width, height, 6, fill=True, stroke=True)


def _draw_pdf_footer(
    c,
    width: float,
    store: str,
    period: str,
    include_internal_note: bool = False,
) -> None:
    c.setFillColor(colors.HexColor(f"#{APPLE_MUTED}"))
    c.setFont(_pdf_font_name(), 8)
    c.drawCentredString(
        width / 2,
        20,
        _pdf_footer_text(store, period, include_internal_note=include_internal_note),
    )


def _pdf_font_name() -> str:
    return _register_pdf_fonts()


def _register_pdf_fonts() -> str:
    global _ACTIVE_PDF_FONT_NAME
    if _ACTIVE_PDF_FONT_NAME:
        return _ACTIVE_PDF_FONT_NAME

    for candidate in PDF_FONT_CANDIDATES:
        font_path = Path(candidate).expanduser()
        if not font_path.exists():
            continue
        try:
            pdfmetrics.registerFont(TTFont(PDF_FONT_NAME, str(font_path)))
            _ACTIVE_PDF_FONT_NAME = PDF_FONT_NAME
            return _ACTIVE_PDF_FONT_NAME
        except Exception:
            continue

    if PDF_FALLBACK_FONT_NAME not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(UnicodeCIDFont(PDF_FALLBACK_FONT_NAME))
    _ACTIVE_PDF_FONT_NAME = PDF_FALLBACK_FONT_NAME
    return _ACTIVE_PDF_FONT_NAME


def _write_header_row(ws, row: int, headers: list[str]) -> None:
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row, col, header)
        cell.font = Font(size=10, bold=True, color=APPLE_TEXT)
        cell.fill = PatternFill("solid", fgColor=APPLE_SOFT)
        cell.border = _light_border()
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row].height = 24


def _write_season_summary_excel_table(
    ws,
    summary: SeasonSummary | None,
    start_row: int,
    start_col: int,
    include_previous_sales_comparison: bool = False,
    hidden_fields: Iterable[str] | None = None,
) -> int:
    if summary is None:
        return start_row
    hidden = _normalize_hidden_fields(hidden_fields)
    headers = ["季号", "SKC", "库存", "销售"]
    widths = [16, 8, 9, 9]
    if include_previous_sales_comparison:
        headers.extend(["上周期销售", "销售变化", "变化率"])
        widths.extend([12, 10, 12])
    headers.extend(["历史累计销量", "折扣", "售罄率", "历史累计售罄率"])
    widths.extend([12, 8, 9, 14])
    if HIDE_FIELD_HISTORICAL_SALES in hidden:
        for header in ("历史累计售罄率", "历史累计销量"):
            remove_index = headers.index(header)
            headers.pop(remove_index)
            widths.pop(remove_index)
    end_col = start_col + len(headers) - 1
    ws.cell(start_row, start_col, "库存销量按季节分布")
    ws.cell(start_row, start_col).font = Font(size=12, bold=True, color=APPLE_TEXT)
    ws.merge_cells(
        start_row=start_row,
        start_column=start_col,
        end_row=start_row,
        end_column=end_col,
    )
    for offset, header in enumerate(headers):
        cell = ws.cell(start_row + 1, start_col + offset, header)
        cell.font = Font(size=9, bold=True, color=APPLE_TEXT)
        cell.fill = PatternFill("solid", fgColor=APPLE_SOFT)
        cell.border = _light_border()
        cell.alignment = Alignment(horizontal="center", vertical="center")

    rows = _season_summary_display_rows(summary)
    for row_offset, row_data in enumerate(rows, start=2):
        row = start_row + row_offset
        values = [
            row_data.label,
            row_data.skc_count,
            row_data.inventory,
            row_data.sales,
        ]
        if include_previous_sales_comparison:
            values.extend(
                [
                    row_data.previous_sales,
                    _metric_delta(row_data.sales, row_data.previous_sales),
                    _format_metric_change_rate_text("销售", row_data.sales, row_data.previous_sales),
                ]
            )
        values.extend(
            [
                row_data.historical_cumulative_sales,
                _season_discount_fraction(row_data.discount),
                row_data.sell_through,
                row_data.historical_sell_through,
            ]
        )
        if HIDE_FIELD_HISTORICAL_SALES in hidden:
            for index in (len(values) - 1, len(values) - 4):
                values.pop(index)
        for col_offset, value in enumerate(values):
            cell = ws.cell(row, start_col + col_offset, value)
            cell.border = _light_border()
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if row_data.is_total:
                cell.font = Font(size=9, bold=True, color=APPLE_TEXT)
                cell.fill = PatternFill("solid", fgColor="FAFAFA")
            if headers[col_offset] == "折扣":
                cell.number_format = "0%"
            elif headers[col_offset] in {"售罄率", "历史累计售罄率"}:
                cell.number_format = "0.0"
            elif col_offset >= 1 and not isinstance(value, str):
                cell.number_format = "0"
            _apply_sales_comparison_font_color(cell, headers[col_offset], value)

    for offset, width in enumerate(widths):
        ws.column_dimensions[get_column_letter(start_col + offset)].width = width
    return start_row + len(rows) + 2


def _light_border() -> Border:
    side = Side(style="thin", color=APPLE_LINE)
    return Border(left=side, right=side, top=side, bottom=side)


def _thin_bottom_border() -> Border:
    return Border(bottom=Side(style="thin", color=APPLE_LINE))


def _format_metric_value(label: str, value: float) -> str:
    if label == "售罄率":
        return f"{value:.1f}%"
    if label == "平均折扣":
        return f"{value:.1f}" if isinstance(value, float) and not value.is_integer() else f"{int(value)}"
    if isinstance(value, float) and not value.is_integer():
        return f"{value:.1f}"
    return f"{int(value)}"


def _has_previous_period(previous_period: str | None) -> bool:
    return bool(str(previous_period or "").strip())


def _metric_delta(current_value: float, previous_value: float) -> float:
    return _to_float(current_value) - _to_float(previous_value)


def _sales_comparison_font_color(value) -> str | None:
    if isinstance(value, (int, float)):
        number = _to_float(value)
    else:
        match = re.search(r"[-+]?\d+(?:\.\d+)?", str(value or ""))
        if not match:
            return None
        number = _to_float(match.group(0))
    if number > 0:
        return SALES_CHANGE_RED
    if number < 0:
        return SALES_CHANGE_GREEN
    return None


def _sales_comparison_text_colors(
    headers: list[str],
    values: list,
) -> list[str | None]:
    return [
        _sales_comparison_font_color(value)
        if header in SALES_COMPARISON_HEADERS
        else None
        for header, value in zip(headers, values)
    ]


def _apply_sales_comparison_font_color(cell, header: str, value) -> None:
    if header not in SALES_COMPARISON_HEADERS:
        return
    color = _sales_comparison_font_color(value)
    if not color:
        return
    font = copy(cell.font)
    font.color = color
    cell.font = font


def _format_metric_delta_text(label: str, current_value: float, previous_value: float) -> str:
    delta = _metric_delta(current_value, previous_value)
    prefix = "销售变化" if label == "销售" else "变化"
    if label == "售罄率":
        return f"{prefix} {delta:+.1f}pt"
    if isinstance(delta, float) and not delta.is_integer():
        return f"{prefix} {delta:+.1f}"
    return f"{prefix} {int(delta):+d}"


def _format_metric_change_rate_text(
    label: str,
    current_value: float,
    previous_value: float,
) -> str:
    previous_value = _to_float(previous_value)
    if label in {"售罄率", "平均折扣"} or previous_value == 0:
        return ""
    change_rate = (_metric_delta(current_value, previous_value) / abs(previous_value)) * 100
    return f"{change_rate:+.1f}%"


def _format_metric_comparison_note(
    label: str,
    current_value: float,
    previous_value: float,
) -> str:
    previous_text = f"上周期 {_format_metric_value(label, previous_value)}"
    delta_text = _format_metric_delta_text(label, current_value, previous_value)
    rate_text = _format_metric_change_rate_text(label, current_value, previous_value)
    if rate_text:
        delta_text = f"{delta_text} ({rate_text})"
    return f"{previous_text}｜{delta_text}"


def _summary_metric_lines(
    label: str,
    current_value: float,
    previous_period: str | None = None,
    previous_kpis: Mapping[str, float] | None = None,
    detail_line: str = "",
) -> list[str]:
    lines = [_format_metric_value(label, current_value)]
    if detail_line:
        lines.append(detail_line)
    if _has_previous_period(previous_period):
        previous_value = _to_float((previous_kpis or {}).get(label, 0.0))
        lines.append(_format_metric_comparison_note(label, current_value, previous_value))
    return lines


def _season_discount_fraction(discount: float) -> float:
    return 1 - (_to_float(discount) / 100)


def _format_season_discount_percent(discount: float) -> str:
    return f"{_season_discount_fraction(discount) * 100:.0f}%"


def _format_national_metric_value(
    national: NationalReport,
    label: str,
    value: float,
    hidden_fields: Iterable[str] | None = None,
) -> str:
    lines = [_format_metric_value(label, value)]
    if label == "库存":
        lines.append(_national_inventory_detail_line(national, hidden_fields=hidden_fields))
    if _has_previous_period(national.previous_period):
        previous_value = national.previous_kpis.get(label, 0.0)
        lines.append(_format_metric_comparison_note(label, value, previous_value))
    return "\n".join(line for line in lines if line)


def _format_size_range(record: ProductRecord) -> str:
    if not record.size_inventory:
        return "-"
    return ", ".join(f"{label}({qty:g})" for label, qty in record.size_inventory)


def _display_discount(record: ProductRecord) -> str:
    return record.discount_label or _format_discount_value(record.discount)


def _excel_discount_value(record: ProductRecord) -> str | int:
    return record.discount_label or int(round(_to_float(record.discount)))


def _format_record_season(record: ProductRecord) -> str:
    return ", ".join(record.season_codes) if record.season_codes else record.season


def _product_card_inventory_text(
    record: ProductRecord,
    include_historical_sales: bool,
    include_previous_sales_comparison: bool = False,
    hidden_fields: Iterable[str] | None = None,
) -> str:
    hidden = _normalize_hidden_fields(hidden_fields)
    parts: list[str] = []
    if HIDE_FIELD_STORE_INVENTORY not in hidden:
        parts.append(f"门店库存 {record.inventory:g}")
    if HIDE_FIELD_WAREHOUSE_INVENTORY not in hidden and record.warehouse_inventory > 0:
        parts.append(f"总库库存 {record.warehouse_inventory:g}")
    if record.other_inventory > 0:
        parts.append(f"其他库存 {record.other_inventory:g}")
    if HIDE_FIELD_TOTAL_SALES not in hidden:
        parts.append(f"总销售 {record.sales:g}")
    text = "  ".join(parts)
    if include_historical_sales and HIDE_FIELD_HISTORICAL_SALES not in hidden:
        text = f"{text}  历史累计销量 {record.historical_cumulative_sales:g}".strip()
    if include_previous_sales_comparison:
        comparison_text = (
            f"上周期销售 {record.previous_sales:g}  "
            f"{_format_metric_delta_text('销售', record.sales, record.previous_sales)}"
        )
        text = f"{text}  {comparison_text}".strip()
    return text


def _product_card_detail_lines(
    record: ProductRecord,
    include_historical_sales: bool,
    include_previous_sales_comparison: bool = False,
    max_chars: int = 24,
    hidden_fields: Iterable[str] | None = None,
) -> list[str]:
    return [
        "".join(run.text for run in line_runs)
        for line_runs in _product_card_detail_line_runs(
            record,
            include_historical_sales,
            include_previous_sales_comparison=include_previous_sales_comparison,
            max_chars=max_chars,
            hidden_fields=hidden_fields,
        )
    ]


def _product_card_detail_line_runs(
    record: ProductRecord,
    include_historical_sales: bool,
    include_previous_sales_comparison: bool = False,
    max_chars: int = 24,
    hidden_fields: Iterable[str] | None = None,
) -> list[list[ProductCardTextRun]]:
    hidden = _normalize_hidden_fields(hidden_fields)
    lines: list[list[ProductCardTextRun]] = []
    inventory_runs: list[ProductCardTextRun] = []

    def append_inventory_part(text: str, is_hidden: bool = False) -> None:
        if inventory_runs:
            inventory_runs.append(ProductCardTextRun("  ", hidden=is_hidden))
        inventory_runs.append(ProductCardTextRun(text, hidden=is_hidden))

    append_inventory_part(
        f"门店库存 {record.inventory:g}",
        HIDE_FIELD_STORE_INVENTORY in hidden,
    )
    if record.warehouse_inventory > 0:
        append_inventory_part(
            f"总库库存 {record.warehouse_inventory:g}",
            HIDE_FIELD_WAREHOUSE_INVENTORY in hidden,
        )
    if record.other_inventory > 0:
        append_inventory_part(
            f"其他库存 {record.other_inventory:g}",
            HIDE_FIELD_STORE_INVENTORY in hidden,
        )
    append_inventory_part(
        f"总销售 {record.sales:g}",
        HIDE_FIELD_TOTAL_SALES in hidden,
    )
    if inventory_runs:
        lines.append(inventory_runs)

    if include_historical_sales:
        historical_hidden = HIDE_FIELD_HISTORICAL_SALES in hidden
        for line in _wrap_text(
            f"历史累计销量 {_format_metric_value('历史累计销量', record.historical_cumulative_sales)}",
            max_chars=max_chars,
        ):
            lines.append(
                [ProductCardTextRun(line, hidden=historical_hidden)]
            )

    if include_previous_sales_comparison:
        comparison_color = _sales_comparison_font_color(
            _metric_delta(record.sales, record.previous_sales)
        )
        comparison_text = (
            f"上周期销售 {_format_metric_value('销售', record.previous_sales)}  "
            f"{_format_metric_delta_text('销售', record.sales, record.previous_sales)}"
        )
        lines.extend(
            [ProductCardTextRun(line, color=comparison_color)]
            for line in _wrap_text(comparison_text, max_chars=max_chars)
        )

    size_text = f"尺码 {_format_size_range(record)}"
    lines.extend(
        [ProductCardTextRun(line)]
        for line in _wrap_text(size_text, max_chars=max(max_chars, 42))
    )
    season = _format_record_season(record) if record.season_codes else ""
    if season:
        lines.extend(
            [ProductCardTextRun(line)]
            for line in _wrap_text(f"季节 {season}", max_chars=max_chars)
        )
    return lines


def _product_card_tag(record: ProductRecord) -> str:
    tags = _product_card_tags(record)
    return tags[0].label if tags else ""


def _product_card_tags(record: ProductRecord) -> tuple[ProductCardTag, ...]:
    tags: list[ProductCardTag] = []
    if record.is_kids:
        tags.append(ProductCardTag("KIDS", APPLE_GREEN))
    if record.is_ip:
        tags.append(ProductCardTag("IP", APPLE_TEXT))
    if record.is_dellalo:
        tags.append(ProductCardTag("DellaLo", APPLE_PINK))
    if record.custom_tag_label:
        tags.append(ProductCardTag(record.custom_tag_label, CUSTOM_TAG_DARK_RED))
    return tuple(tags)


def _national_skc_count_note(hidden_fields: Iterable[str] | None = None) -> str:
    return NATIONAL_SKC_COUNT_NOTE


def _national_summary_note_lines(hidden_fields: Iterable[str] | None = None) -> list[str]:
    return [_national_skc_count_note(hidden_fields)]


def _national_inventory_detail_line(
    national: NationalReport,
    hidden_fields: Iterable[str] | None = None,
) -> str:
    hidden = _normalize_hidden_fields(hidden_fields)
    parts: list[str] = []
    if HIDE_FIELD_WAREHOUSE_INVENTORY not in hidden:
        parts.append(f"总库 {national.warehouse_inventory:g}")
    fragrance_inventory = max(
        0.0,
        _to_float(national.fragrance_warehouse_inventory),
    )
    if fragrance_inventory > 0:
        parts.append(f"香水仓 {fragrance_inventory:g}")
    parts.append(f"*其他机构 {national.other_institution_inventory:g}")
    if HIDE_FIELD_STORE_INVENTORY not in hidden:
        store_inventory = max(
            0.0,
            _to_float(national.store_inventory) - fragrance_inventory,
        )
        parts.append(f"门店 {store_inventory:g}")
    return "｜".join(parts)


def _national_other_institution_note(national: NationalReport) -> str:
    codes = [
        str(code).strip()
        for code in national.other_institution_codes
        if str(code).strip()
    ]
    if not codes:
        return ""
    return f"*其他机构包含的机构编码：{'、'.join(codes)}"


def _national_inventory_reconciliation_note(national: NationalReport) -> str:
    if national.season_summary is None:
        return ""
    top_inventory = _to_float(national.kpis.get("库存", 0.0))
    season_inventory = _to_float(national.season_summary.all_total.inventory)
    gap = top_inventory - season_inventory
    gap_text = "0" if abs(gap) < 0.5 else f"{gap:+g}"
    note = (
        "库存核对："
        f"顶部库存 {_format_metric_value('库存', top_inventory)} ｜ "
        f"季节表总计库存 {_format_metric_value('库存', season_inventory)} ｜ "
        f"差异 {gap_text}"
    )
    if abs(gap) >= 0.5:
        note += "（未进入季节表的库存）"
    return note


def _wrap_text(text: str, max_chars: int) -> list[str]:
    if max_chars < 1:
        raise ValueError("max_chars must be at least 1")
    if len(text) <= max_chars:
        return [text]

    chunks = re.split(r"(?<=, )", text)
    lines: list[str] = []
    current = ""
    for chunk in chunks:
        if not chunk:
            continue
        if len(chunk) > max_chars:
            if current:
                lines.append(current)
                current = ""
            for index in range(0, len(chunk), max_chars):
                lines.append(chunk[index : index + max_chars])
            continue
        if current and len(current) + len(chunk) > max_chars:
            lines.append(current)
            current = chunk
        else:
            current += chunk
    if current:
        lines.append(current)
    return lines


def _pdf_footer_text(
    store: str,
    period: str,
    include_internal_note: bool = False,
) -> str:
    text = f"{store} 商品销量报告｜{period}"
    if include_internal_note:
        text += "｜仅供内部参考"
    return text


def _to_float(value) -> float:
    if value in ("", None):
        return 0.0
    try:
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def _safe_percent(numerator: float, denominator: float) -> float:
    return (numerator / denominator * 100) if denominator else 0.0


def _average(values: Iterable[float]) -> float:
    values_list = list(values)
    return sum(values_list) / len(values_list) if values_list else 0.0


def _discount_values_for_average(values: Iterable[float]) -> list[float]:
    values_list = [_to_float(value) for value in values]
    if not values_list:
        return []
    filtered = [value for value in values_list if value != 100]
    return filtered or values_list


def _weighted_average_discount_from_pairs(
    pairs: Iterable[tuple[float, float]],
) -> float:
    pair_list = [(_to_float(discount), _to_float(weight)) for discount, weight in pairs]
    weighted_pairs = [
        (discount, weight)
        for discount, weight in pair_list
        if discount != 100 and weight > 0
    ]
    if weighted_pairs:
        total_weight = sum(weight for _, weight in weighted_pairs)
        if total_weight:
            return sum(discount * weight for discount, weight in weighted_pairs) / total_weight
    return _average(_discount_values_for_average(discount for discount, _weight in pair_list))


def _weighted_average_discount_from_records(records: Iterable[ProductRecord]) -> float:
    return _weighted_average_discount_from_record_list(list(records))


def _weighted_average_discount_from_record_list(
    records: list[ProductRecord],
    exclude_defects: bool = False,
) -> float:
    selected_records = [
        record
        for record in records
        if not exclude_defects or not is_defect_skc(record.skc)
    ]
    if exclude_defects and not selected_records:
        selected_records = records
    return _weighted_average_discount_from_pairs(
        (
            _to_float(record.discount),
            _to_float(record.price) * _to_float(record.inventory),
        )
        for record in selected_records
    )


def _weighted_average_discount_from_items(items: Iterable[SeasonMetricItem]) -> float:
    return _weighted_average_discount_from_pairs(
        (
            _to_float(item.discount),
            _to_float(item.price) * _to_float(item.inventory),
        )
        for item in items
    )


def _season_summary_row(
    label: str,
    records: list[ProductRecord],
    is_total: bool = False,
) -> SeasonSummaryRow:
    return _season_summary_row_from_items(
        label,
        _season_metric_items_for_records(records),
        is_total=is_total,
    )


def _season_summary_row_from_items(
    label: str,
    items: Iterable[SeasonMetricItem],
    is_total: bool = False,
) -> SeasonSummaryRow:
    items_list = list(items)
    inventory = sum(item.inventory for item in items_list)
    sales = sum(item.sales for item in items_list)
    previous_sales = sum(item.previous_sales for item in items_list)
    historical_sales_by_key: OrderedDict[tuple[str, str], float] = OrderedDict()
    for item in items_list:
        history_key = item.historical_key or item.product_key
        if not history_key:
            continue
        historical_sales_by_key.setdefault(
            (history_key, item.season),
            item.historical_cumulative_sales,
        )
    historical_cumulative_sales = sum(historical_sales_by_key.values())
    return SeasonSummaryRow(
        label=label,
        skc_count=len(
            {
                item.product_key
                for item in items_list
                if item.product_key and item.inventory > 0
            }
        ),
        inventory=inventory,
        sales=sales,
        discount=_weighted_average_discount_from_items(items_list),
        sell_through=_safe_percent(sales, sales + inventory),
        historical_cumulative_sales=historical_cumulative_sales,
        historical_sell_through=_safe_percent(
            historical_cumulative_sales,
            historical_cumulative_sales + inventory,
        ),
        previous_sales=previous_sales,
        is_total=is_total,
    )


def _season_metric_items_for_records(
    records: Iterable[ProductRecord],
) -> list[SeasonMetricItem]:
    items: list[SeasonMetricItem] = []
    for record in records:
        items.extend(_record_season_metric_items(record))
    return items


def _record_season_metric_items(record: ProductRecord) -> tuple[SeasonMetricItem, ...]:
    return record.season_metrics or (_season_metric_item(record),)


def _season_metric_item(
    record: ProductRecord,
    season: str | None = None,
    product_key: str | None = None,
    discount: float | None = None,
    price: float | None = None,
    previous_sales: float | None = None,
    historical_cumulative_sales: float | None = None,
    historical_key: str | None = None,
) -> SeasonMetricItem:
    key = str(product_key or record.skc).strip()
    return SeasonMetricItem(
        product_key=key,
        season=str(season or record.metric_season or record.season).strip(),
        inventory=record.inventory,
        sales=record.sales,
        discount=record.discount if discount is None else _to_float(discount),
        price=record.price if price is None else _to_float(price),
        previous_sales=(
            record.previous_sales
            if previous_sales is None
            else _to_float(previous_sales)
        ),
        historical_cumulative_sales=(
            record.historical_cumulative_sales
            if historical_cumulative_sales is None
            else _to_float(historical_cumulative_sales)
        ),
        historical_key=str(historical_key or record.skc or key).strip(),
    )


def _join_metric_seasons(items: Iterable[SeasonMetricItem]) -> str:
    seasons: OrderedDict[str, None] = OrderedDict()
    for item in items:
        if item.season:
            seasons.setdefault(item.season, None)
    return ", ".join(seasons)


def _season_summary_display_rows(summary: SeasonSummary) -> list[SeasonSummaryRow]:
    if not summary.season_ranges:
        return summary.detail_rows + summary.segment_rows + [summary.all_total]

    rows: list[SeasonSummaryRow] = []
    inserted_segments: set[int] = set()
    for detail_row in summary.detail_rows:
        rows.append(detail_row)
        for index, (_, range_from, range_to) in enumerate(summary.season_ranges):
            if index in inserted_segments:
                continue
            if not _season_in_range(detail_row.label, range_from, range_to):
                continue
            has_later_detail_in_range = any(
                _season_in_range(candidate.label, range_from, range_to)
                and _season_sort_key(candidate.label) > _season_sort_key(detail_row.label)
                for candidate in summary.detail_rows
            )
            if has_later_detail_in_range:
                continue
            if index < len(summary.segment_rows):
                rows.append(summary.segment_rows[index])
                inserted_segments.add(index)

    for index, segment_row in enumerate(summary.segment_rows):
        if index not in inserted_segments:
            rows.append(segment_row)
    rows.append(summary.all_total)
    return rows


def _normalize_season_ranges(
    season_ranges: Iterable[SeasonRangeSpec] | None,
) -> list[SeasonRangeSpec]:
    ranges: list[SeasonRangeSpec] = []
    for index, raw_range in enumerate(season_ranges or (), start=1):
        parts = tuple(str(part).strip() for part in raw_range)
        if len(parts) == 2:
            range_from, range_to = parts
            label = f"{range_from}-{range_to}汇总"
        elif len(parts) == 3:
            label, range_from, range_to = parts
            label = label or f"{range_from}-{range_to}汇总"
        else:
            raise ValueError("Season ranges must contain label/from/to values.")
        if not range_from and not range_to:
            continue
        if not range_from or not range_to:
            raise ValueError("Season range start and end must both be selected.")
        if _season_sort_key(range_from) > _season_sort_key(range_to):
            raise ValueError("Season range start must be earlier than or equal to end.")
        ranges.append((label or f"区间{index}汇总", range_from, range_to))
    return ranges


def _default_three_season_ranges(seasons: list[str]) -> list[SeasonRangeSpec]:
    ordered = [season for season in sorted({season for season in seasons if season}, key=_season_sort_key)]
    if not ordered:
        return []

    preferred = [
        (_first_season_at_or_after(ordered, 21), _last_season_at_or_before(ordered, 23)),
        (_first_season_at_or_after(ordered, 24), _last_season_at_or_before(ordered, 25)),
        (_first_season_at_or_after(ordered, 26), _last_season_at_or_before(ordered, 26)),
    ]
    ranges = [
        (_season_range_default_label(start, end), start, end)
        for start, end in preferred
        if start and end and _season_sort_key(start) <= _season_sort_key(end)
    ]
    if ranges:
        return ranges[:3]

    chunk_size = max(1, math.ceil(len(ordered) / 3))
    fallback: list[SeasonRangeSpec] = []
    for index in range(0, len(ordered), chunk_size):
        chunk = ordered[index : index + chunk_size]
        if chunk:
            fallback.append((_season_range_default_label(chunk[0], chunk[-1]), chunk[0], chunk[-1]))
        if len(fallback) == 3:
            break
    return fallback


def _filter_enabled_season_ranges(
    ranges: Iterable[SeasonRangeSpec],
    enabled_flags: Iterable[bool] | None,
) -> list[SeasonRangeSpec]:
    range_list = list(ranges)
    if enabled_flags is None:
        return range_list
    flags = list(enabled_flags)
    return [
        range_spec
        for index, range_spec in enumerate(range_list)
        if index < len(flags) and flags[index]
    ]


def _season_range_default_label(start: str, end: str) -> str:
    start_year = _season_year(start)
    end_year = _season_year(end)
    if start_year == end_year and start_year > -1:
        return f"{start_year:02d}汇总"
    return f"{start}-{end}汇总"


def _first_season_at_or_after(seasons: list[str], year: int) -> str:
    for season in seasons:
        if _season_year(season) >= year:
            return season
    return ""


def _last_season_at_or_before(seasons: list[str], year: int) -> str:
    selected = ""
    for season in seasons:
        if _season_year(season) <= year:
            selected = season
    return selected


def _record_summary_season(record: ProductRecord) -> str:
    return str(record.metric_season or record.season).strip()


def _season_in_range(season: str, season_from: str, season_to: str) -> bool:
    if not season:
        return False
    season_key = _season_sort_key(season)
    if season_from and season_key < _season_sort_key(season_from):
        return False
    if season_to and season_key > _season_sort_key(season_to):
        return False
    return True


def _season_sort_key(season: str) -> tuple[int, int, str]:
    value = str(season).strip().upper()
    match = re.search(r"(\d{2})", value)
    year = int(match.group(1)) if match else 99
    season_rank = 9
    if "SS" in value:
        season_rank = 0
    elif "FW" in value:
        season_rank = 1
    return year, season_rank, value


def _season_year(season: str) -> int:
    match = re.search(r"(\d{2})", str(season).strip())
    return int(match.group(1)) if match else -1


def _safe_filename(value: str) -> str:
    cleaned = re.sub(r"[^\w\u4e00-\u9fff.-]+", "_", str(value).strip())
    return cleaned.strip("._") or "report"


def _validate_export_scope(export_scope: str) -> None:
    if export_scope not in EXPORT_SCOPE_LABELS:
        allowed = ", ".join(EXPORT_SCOPE_LABELS)
        raise ValueError(f"Invalid export scope: {export_scope}. Expected one of: {allowed}")


def _validate_aggregation_mode(aggregation_mode: str) -> None:
    if aggregation_mode not in AGGREGATION_MODE_LABELS:
        allowed = ", ".join(AGGREGATION_MODE_LABELS)
        raise ValueError(
            f"Invalid aggregation mode: {aggregation_mode}. Expected one of: {allowed}"
        )


def _uses_style_color_aggregation(aggregation_mode: str) -> bool:
    return aggregation_mode in {
        AGGREGATION_STYLE_COLOR,
        AGGREGATION_STYLE_COLOR_MULTI_SEASON,
    }


def _normalize_hidden_fields(hidden_fields: Iterable[str] | None) -> set[str]:
    if hidden_fields is None:
        return set()
    normalized = {str(field).strip() for field in hidden_fields if str(field).strip()}
    invalid = normalized.difference(HIDE_FIELD_LABELS)
    if invalid:
        raise ValueError(
            f"Invalid hidden fields: {', '.join(sorted(invalid))}. "
            f"Expected one of: {', '.join(HIDE_FIELD_LABELS)}"
        )
    return normalized


def _hidden_field_log_text(hidden_fields: Iterable[str] | None) -> str:
    hidden = _normalize_hidden_fields(hidden_fields)
    if not hidden:
        return "隐藏字段：未选择"
    labels = [
        label
        for field, label in HIDE_FIELD_LABELS.items()
        if field in hidden
    ]
    return f"隐藏字段白色显示：{'、'.join(labels)}"


def _selection_value_is_true(value: object) -> bool:
    if isinstance(value, str):
        return value.strip().lower() in {"1", "true", "yes", "on"}
    return bool(value)


def _selected_hidden_fields_from_states(
    states: Mapping[str, tuple[object, bool]],
    remembered_states: Mapping[str, object] | None = None,
) -> list[str] | None:
    remembered_states = remembered_states or {}
    selected = [
        field
        for field in HIDE_FIELD_LABELS
        if (
            field in states
            and (_selection_value_is_true(states[field][0]) or states[field][1])
        )
        or _selection_value_is_true(remembered_states.get(field, False))
    ]
    return selected or None


def _hidden_field_state_log_text(
    states: Mapping[str, tuple[object, bool]],
    remembered_states: Mapping[str, object] | None = None,
) -> str:
    remembered_states = remembered_states or {}
    parts = []
    for field, label in HIDE_FIELD_LABELS.items():
        value, widget_selected = states.get(field, (False, False))
        remembered_selected = _selection_value_is_true(remembered_states.get(field, False))
        state = (
            "1"
            if _selection_value_is_true(value) or widget_selected or remembered_selected
            else "0"
        )
        parts.append(f"{label}={state}")
    return f"隐藏字段勾选状态：{'；'.join(parts)}"


def _product_section_columns(
    include_historical_sales: bool = False,
    include_previous_sales: bool = False,
    hidden_fields: Iterable[str] | None = None,
    size_width: int = 10,
) -> list[tuple[str, int, object]]:
    columns: list[tuple[str, int, object]] = [
        ("图片", 14, None),
        ("SKC", 22, lambda record: record.skc),
        ("价格", 12, lambda record: record.price),
        ("折扣", 10, _excel_discount_value),
        ("门店库存", 10, lambda record: record.inventory),
        ("总销售", 12, lambda record: record.sales),
    ]
    if include_previous_sales:
        columns.extend(
            [
                ("上周期销售", 12, lambda record: record.previous_sales),
                ("销售变化", 12, lambda record: _metric_delta(record.sales, record.previous_sales)),
            ]
        )
    if include_historical_sales:
        columns.append(("历史累计销量", 12, lambda record: record.historical_cumulative_sales))
    columns.extend(
        [
            ("售罄率", 10, lambda record: record.sell_through),
            ("库存尺码", size_width, _format_size_range),
            ("季号", 10, _format_record_season),
            ("类别", 10, lambda record: record.category),
        ]
    )
    return columns


def _product_section_hidden_headers(hidden_fields: Iterable[str] | None = None) -> set[str]:
    hidden = _normalize_hidden_fields(hidden_fields)
    headers: set[str] = set()
    if HIDE_FIELD_STORE_INVENTORY in hidden:
        headers.add("门店库存")
    if HIDE_FIELD_TOTAL_SALES in hidden:
        headers.add("总销售")
    if HIDE_FIELD_HISTORICAL_SALES in hidden:
        headers.add("历史累计销量")
    return headers


def _product_section_widths(
    include_historical_sales: bool = False,
    include_previous_sales: bool = False,
    hidden_fields: Iterable[str] | None = None,
    size_width: int = 10,
) -> list[int]:
    return [width for _, width, _ in _product_section_columns(
        include_historical_sales=include_historical_sales,
        include_previous_sales=include_previous_sales,
        hidden_fields=hidden_fields,
        size_width=size_width,
    )]


def _find_historical_sales_file(sales_path: Path) -> Path | None:
    for pattern in ("ALL*.xls", "all*.xls"):
        matches = sorted(
            path for path in sales_path.parent.glob(pattern) if path != sales_path
        )
        if matches:
            return matches[0]
    return None


def _unique_sheet_name(name: str, used: set[str]) -> str:
    base = re.sub(r"[:\\/?*\[\]]", "_", name).strip() or "Store"
    base = base[:31]
    candidate = base
    suffix = 1
    while candidate in used:
        tail = f"_{suffix}"
        candidate = f"{base[:31 - len(tail)]}{tail}"
        suffix += 1
    return candidate


def _truncate(text: str, limit: int) -> str:
    return text if len(text) <= limit else text[: limit - 1] + "…"


def _emit(progress: ProgressCallback | None, message: str) -> None:
    if progress:
        progress(message)


def _group_filter_from_selection(
    group_values: list[str],
    selected_indices: Iterable[int],
) -> list[str] | None:
    selected = list(selected_indices)
    if not group_values or len(selected) == len(group_values):
        return None
    return [group_values[index] for index in selected]


def _run_gui() -> None:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    class ProductSalesReporterApp:
        def __init__(self, root: tk.Tk) -> None:
            self.root = root
            self.root.title(f"Product Sales Report Generator {APP_VERSION}")
            self.root.geometry("1040x980")
            self.root.minsize(940, 860)

            self.skc_file = tk.StringVar()
            self.sales_file = tk.StringVar()
            self.previous_sales_file = tk.StringVar()
            self.all_sales_file = tk.StringVar()
            self.skc_filter_file = tk.StringVar()
            self.style_color_tag_file = tk.StringVar()
            self.output_dir = tk.StringVar()
            self.top_n = tk.IntVar(value=20)
            self.export_scope = tk.StringVar(value=EXPORT_SCOPE_STORE)
            self.aggregation_mode = tk.StringVar(value=AGGREGATION_SKC)
            self.season_from = tk.StringVar()
            self.season_to = tk.StringVar()
            self.include_season_summary = tk.BooleanVar(value=True)
            self.season_range_vars: list[tuple[tk.StringVar, tk.StringVar]] = [
                (tk.StringVar(), tk.StringVar())
                for _ in range(3)
            ]
            self.season_range_enabled_vars: list[tk.BooleanVar] = [
                tk.BooleanVar(value=True)
                for _ in range(3)
            ]
            self.season_range_label_vars: list[tk.StringVar] = [
                tk.StringVar()
                for _ in range(3)
            ]
            self.season_range_combos: list[tuple[ttk.Combobox, ttk.Combobox]] = []
            self.season_range_row_widgets: list[list] = []
            self.group_values: list[str] = []
            self.season_values: list[str] = []
            self.season_filter_values: list[str] = []
            self.hidden_field_vars: dict[str, tk.IntVar] = {
                field: tk.IntVar(value=0)
                for field in HIDE_FIELD_LABELS
            }
            self.hidden_field_selected: dict[str, bool] = {
                field: False
                for field in HIDE_FIELD_LABELS
            }
            self.hidden_field_checks: dict[str, ttk.Checkbutton] = {}
            for field, variable in self.hidden_field_vars.items():
                variable.trace_add(
                    "write",
                    lambda *_args, field=field: self._sync_hidden_field(field),
                )
            self.store_values: list[str] = []
            self.store_source_file = ""

            self._build_ui()

        def _build_ui(self) -> None:
            self.root.configure(bg="#F5F5F7")
            frame = ttk.Frame(self.root, padding=14)
            frame.pack(fill="both", expand=True)

            title = ttk.Label(
                frame,
                text=f"Product Sales Report Generator {APP_VERSION}",
                font=("Microsoft YaHei", 18, "bold"),
            )
            title.grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))

            self._file_row(frame, 1, "SKC + Picture .xlsx", self.skc_file, self._browse_skc)
            self._file_row(frame, 2, "Store Sales .xls", self.sales_file, self._browse_sales)
            self._file_row(frame, 3, "Previous Store Sales .xls (Optional)", self.previous_sales_file, self._browse_previous_sales)
            self._file_row(frame, 4, "ALL Historical Sales .xls", self.all_sales_file, self._browse_all_sales)
            self._file_row(frame, 5, "SKC Filter .xlsx/.xls", self.skc_filter_file, self._browse_skc_filter)
            self._file_row(frame, 6, "SKC Tag Import (A=SKC, B=Tag)", self.style_color_tag_file, self._browse_style_color_tag)
            self._file_row(frame, 7, "Output Folder", self.output_dir, self._browse_output)

            ttk.Label(frame, text="Products per section").grid(row=8, column=0, sticky="w", pady=4)
            ttk.Spinbox(frame, from_=1, to=50, textvariable=self.top_n, width=8).grid(
                row=8, column=1, sticky="w", pady=4
            )

            ttk.Label(frame, text="Export Option").grid(row=9, column=0, sticky="nw", pady=4)
            export_frame = ttk.Frame(frame)
            export_frame.grid(row=9, column=1, sticky="w", padx=10, pady=4)
            for col, (scope, label) in enumerate(EXPORT_SCOPE_LABELS.items()):
                ttk.Radiobutton(
                    export_frame,
                    text=label,
                    variable=self.export_scope,
                    value=scope,
                ).grid(row=0, column=col, sticky="w", padx=(0, 12))

            ttk.Label(frame, text="Aggregation").grid(row=10, column=0, sticky="nw", pady=4)
            aggregation_frame = ttk.Frame(frame)
            aggregation_frame.grid(row=10, column=1, sticky="w", padx=10, pady=4)
            for col, (mode, label) in enumerate(AGGREGATION_MODE_LABELS.items()):
                ttk.Radiobutton(
                    aggregation_frame,
                    text=label,
                    variable=self.aggregation_mode,
                    value=mode,
                ).grid(row=0, column=col, sticky="w", padx=(0, 12))

            ttk.Label(frame, text="Hide Fields").grid(row=11, column=0, sticky="nw", pady=4)
            hidden_fields_frame = ttk.Frame(frame)
            hidden_fields_frame.grid(row=11, column=1, sticky="w", padx=10, pady=4)
            for index, (field, label) in enumerate(HIDE_FIELD_LABELS.items()):
                check = ttk.Checkbutton(
                    hidden_fields_frame,
                    text=label,
                    variable=self.hidden_field_vars[field],
                    onvalue=1,
                    offvalue=0,
                    command=lambda field=field: self._sync_hidden_field(field),
                )
                check.bind(
                    "<ButtonRelease-1>",
                    lambda _event, field=field: self._sync_hidden_field_after_idle(field),
                    add="+",
                )
                check.bind(
                    "<KeyRelease-space>",
                    lambda _event, field=field: self._sync_hidden_field_after_idle(field),
                    add="+",
                )
                check.grid(row=0, column=index, sticky="w", padx=(0, 16), pady=2)
                self.hidden_field_checks[field] = check

            ttk.Label(frame, text="Season Ranges (ALL column K)").grid(
                row=12, column=0, sticky="nw", pady=4
            )
            season_frame = ttk.Frame(frame)
            season_frame.grid(row=12, column=1, sticky="w", padx=10, pady=4)
            self.season_range_combos = []
            self.season_range_row_widgets = []
            ttk.Checkbutton(
                season_frame,
                text="显示库存销量按季节分布",
                variable=self.include_season_summary,
                command=self._toggle_season_range_section,
            ).grid(row=0, column=0, columnspan=6, sticky="w", pady=(0, 4))
            for index, (from_var, to_var) in enumerate(self.season_range_vars):
                row_number = index + 1
                row_widgets: list = []
                range_check = ttk.Checkbutton(
                    season_frame,
                    text=f"显示区间{index + 1}",
                    variable=self.season_range_enabled_vars[index],
                    command=lambda i=index: self._toggle_season_range_row(i),
                )
                range_check.grid(row=row_number, column=0, sticky="w", pady=2)
                row_widgets.append(range_check)
                from_label = ttk.Label(season_frame, text="从")
                from_label.grid(row=row_number, column=1, sticky="w", padx=(8, 4), pady=2)
                row_widgets.append(from_label)
                from_combo = ttk.Combobox(
                    season_frame,
                    textvariable=from_var,
                    width=10,
                    state="readonly",
                )
                to_combo = ttk.Combobox(
                    season_frame,
                    textvariable=to_var,
                    width=10,
                    state="readonly",
                )
                from_combo.grid(row=row_number, column=2, sticky="w", pady=2)
                row_widgets.append(from_combo)
                to_label = ttk.Label(season_frame, text="至")
                to_label.grid(row=row_number, column=3, padx=8, pady=2)
                row_widgets.append(to_label)
                to_combo.grid(row=row_number, column=4, sticky="w", pady=2)
                row_widgets.append(to_combo)
                name_label = ttk.Label(season_frame, text="名称")
                name_label.grid(row=row_number, column=5, padx=(12, 4), pady=2)
                row_widgets.append(name_label)
                name_entry = ttk.Entry(
                    season_frame,
                    textvariable=self.season_range_label_vars[index],
                    width=16,
                )
                name_entry.grid(row=row_number, column=6, sticky="w", pady=2)
                row_widgets.append(name_entry)
                self.season_range_combos.append((from_combo, to_combo))
                self.season_range_row_widgets.append(row_widgets)

            ttk.Label(frame, text="ALL Group Filter (column I)").grid(
                row=13, column=0, sticky="nw", pady=6
            )
            group_frame = ttk.Frame(frame)
            group_frame.grid(row=13, column=1, sticky="nsew", padx=10, pady=6)
            self.group_listbox = tk.Listbox(
                group_frame,
                selectmode="multiple",
                height=7,
                exportselection=False,
                relief="flat",
            )
            group_scroll = ttk.Scrollbar(
                group_frame,
                orient="vertical",
                command=self.group_listbox.yview,
            )
            self.group_listbox.configure(yscrollcommand=group_scroll.set)
            self.group_listbox.grid(row=0, column=0, sticky="nsew")
            group_scroll.grid(row=0, column=1, sticky="ns")
            group_buttons = ttk.Frame(group_frame)
            group_buttons.grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))
            ttk.Button(group_buttons, text="Select All", command=self._select_all_groups).grid(
                row=0, column=0, padx=(0, 6)
            )
            ttk.Button(group_buttons, text="Clear", command=self._clear_group_selection).grid(
                row=0, column=1
            )
            group_frame.columnconfigure(0, weight=1)
            group_frame.rowconfigure(0, weight=1)

            ttk.Label(frame, text="Season Filter (ALL column K)").grid(
                row=14, column=0, sticky="nw", pady=6
            )
            season_filter_frame = ttk.Frame(frame)
            season_filter_frame.grid(row=14, column=1, sticky="nsew", padx=10, pady=6)
            self.season_filter_listbox = tk.Listbox(
                season_filter_frame,
                selectmode="multiple",
                height=11,
                exportselection=False,
                relief="flat",
                font=("Microsoft YaHei", 10),
            )
            season_filter_scroll = ttk.Scrollbar(
                season_filter_frame,
                orient="vertical",
                command=self.season_filter_listbox.yview,
            )
            self.season_filter_listbox.configure(yscrollcommand=season_filter_scroll.set)
            self.season_filter_listbox.grid(row=0, column=0, sticky="nsew")
            season_filter_scroll.grid(row=0, column=1, sticky="ns")
            season_filter_buttons = ttk.Frame(season_filter_frame)
            season_filter_buttons.grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))
            ttk.Button(
                season_filter_buttons,
                text="Select All",
                command=self._select_all_seasons,
            ).grid(row=0, column=0, padx=(0, 6))
            ttk.Button(
                season_filter_buttons,
                text="Clear",
                command=self._clear_season_selection,
            ).grid(row=0, column=1)
            season_filter_frame.columnconfigure(0, weight=1)
            season_filter_frame.rowconfigure(0, weight=1)

            ttk.Label(frame, text="Store Filter (store reports only)").grid(
                row=15, column=0, sticky="nw", pady=6
            )
            store_frame = ttk.Frame(frame)
            store_frame.grid(row=15, column=1, sticky="nsew", padx=10, pady=6)
            self.store_listbox = tk.Listbox(
                store_frame,
                selectmode="multiple",
                height=8,
                exportselection=False,
                relief="flat",
            )
            store_scroll = ttk.Scrollbar(
                store_frame,
                orient="vertical",
                command=self.store_listbox.yview,
            )
            self.store_listbox.configure(yscrollcommand=store_scroll.set)
            self.store_listbox.grid(row=0, column=0, sticky="nsew")
            store_scroll.grid(row=0, column=1, sticky="ns")
            store_buttons = ttk.Frame(store_frame)
            store_buttons.grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))
            ttk.Button(store_buttons, text="Select All", command=self._select_all_stores).grid(
                row=0, column=0, padx=(0, 6)
            )
            ttk.Button(store_buttons, text="Clear", command=self._clear_store_selection).grid(
                row=0, column=1
            )
            store_frame.columnconfigure(0, weight=1)
            store_frame.rowconfigure(0, weight=1)

            self.generate_button = ttk.Button(frame, text="Generate", command=self._generate)
            self.generate_button.grid(row=16, column=0, sticky="w", pady=(6, 4))

            self.log = tk.Text(frame, height=5, wrap="word", relief="flat", bg="white")
            self.log.grid(row=17, column=0, columnspan=3, sticky="nsew", pady=(4, 0))
            self.log.configure(state="disabled")

            frame.columnconfigure(1, weight=1)
            frame.rowconfigure(13, weight=1)
            frame.rowconfigure(14, weight=3)
            frame.rowconfigure(15, weight=2)
            frame.rowconfigure(17, weight=1)

        def _file_row(self, frame, row, label, variable, command) -> None:
            ttk.Label(frame, text=label).grid(row=row, column=0, sticky="w", pady=3)
            ttk.Entry(frame, textvariable=variable).grid(row=row, column=1, sticky="ew", padx=8, pady=3)
            ttk.Button(frame, text="Browse", command=command).grid(row=row, column=2, pady=3)

        def _browse_skc(self) -> None:
            path = filedialog.askopenfilename(
                title="Select SKC picture workbook",
                filetypes=[("Excel workbook", "*.xlsx")],
            )
            if path:
                self.skc_file.set(path)

        def _browse_sales(self) -> None:
            path = filedialog.askopenfilename(
                title="Select sales workbook",
                filetypes=[("Excel 97-2003 workbook", "*.xls")],
            )
            if path:
                self.sales_file.set(path)
                self._load_store_options(Path(path))
                if not self.all_sales_file.get():
                    all_path = _find_historical_sales_file(Path(path))
                    if all_path:
                        self.all_sales_file.set(str(all_path))
                        self._load_all_groups(all_path)

        def _browse_previous_sales(self) -> None:
            path = filedialog.askopenfilename(
                title="Select previous sales workbook",
                filetypes=[("Excel 97-2003 workbook", "*.xls")],
            )
            if path:
                self.previous_sales_file.set(path)

        def _browse_all_sales(self) -> None:
            path = filedialog.askopenfilename(
                title="Select ALL historical sales workbook",
                filetypes=[("Excel 97-2003 workbook", "*.xls")],
            )
            if path:
                self.all_sales_file.set(path)
                self._load_all_groups(Path(path))

        def _browse_skc_filter(self) -> None:
            path = filedialog.askopenfilename(
                title="Select SKC filter workbook",
                filetypes=[
                    ("Excel workbook", "*.xlsx *.xls"),
                    ("Excel 2007+ workbook", "*.xlsx"),
                    ("Excel 97-2003 workbook", "*.xls"),
                ],
            )
            if path:
                self.skc_filter_file.set(path)

        def _browse_style_color_tag(self) -> None:
            path = filedialog.askopenfilename(
                title="Select SKC tag workbook (column A = SKC, column B = tag)",
                filetypes=[
                    ("Excel workbook", "*.xlsx *.xls"),
                    ("Excel 2007+ workbook", "*.xlsx"),
                    ("Excel 97-2003 workbook", "*.xls"),
                ],
            )
            if path:
                self.style_color_tag_file.set(path)

        def _browse_output(self) -> None:
            path = filedialog.askdirectory(title="Select output folder")
            if path:
                self.output_dir.set(path)

        def _load_store_options(self, path: Path) -> None:
            try:
                self.store_values = read_store_options(path)
                self.store_source_file = str(path)
            except Exception as exc:
                self.store_values = []
                self.store_source_file = ""
                messagebox.showerror("Sales file error", f"Unable to read store list: {exc}")
                return

            self.store_listbox.delete(0, "end")
            for store in self.store_values:
                self.store_listbox.insert("end", store)
            self._select_all_stores()
            self._append_log(f"已加载 {len(self.store_values)} 家门店，默认全选。")

        def _load_all_groups(self, path: Path) -> None:
            try:
                metrics = read_all_product_metrics(path)
                self.group_values = all_product_groups(metrics)
                self.season_values = all_product_seasons(metrics)
                self.season_filter_values = list(self.season_values)
            except Exception as exc:
                self.group_values = []
                self.season_values = []
                self.season_filter_values = []
                self.group_listbox.delete(0, "end")
                self.season_filter_listbox.delete(0, "end")
                messagebox.showerror("ALL file error", f"Unable to read ALL groups: {exc}")
                return

            self.group_listbox.delete(0, "end")
            for group in self.group_values:
                self.group_listbox.insert("end", group)
            self._select_all_groups()
            self.season_filter_listbox.delete(0, "end")
            for season in self.season_filter_values:
                self.season_filter_listbox.insert("end", season)
            self._select_all_seasons()
            for from_combo, to_combo in self.season_range_combos:
                from_combo.configure(values=self.season_values)
                to_combo.configure(values=self.season_values)
            defaults = _default_three_season_ranges(self.season_values)
            for index, (from_var, to_var) in enumerate(self.season_range_vars):
                if index < len(defaults):
                    label, range_from, range_to = defaults[index]
                    self.season_range_enabled_vars[index].set(True)
                    self.season_range_label_vars[index].set(label)
                    from_var.set(range_from)
                    to_var.set(range_to)
                else:
                    self.season_range_enabled_vars[index].set(False)
                    self.season_range_label_vars[index].set("")
                    from_var.set("")
                    to_var.set("")
                self._toggle_season_range_row(index)
            self._toggle_season_range_section()
            self._append_log(
                f"已加载 {len(self.group_values)} 个ALL组别、"
                f"{len(self.season_filter_values)} 个季号，默认全选。"
            )

        def _select_all_groups(self) -> None:
            self.group_listbox.selection_set(0, "end")

        def _clear_group_selection(self) -> None:
            self.group_listbox.selection_clear(0, "end")

        def _select_all_seasons(self) -> None:
            self.season_filter_listbox.selection_set(0, "end")

        def _clear_season_selection(self) -> None:
            self.season_filter_listbox.selection_clear(0, "end")

        def _select_all_stores(self) -> None:
            self.store_listbox.selection_set(0, "end")

        def _clear_store_selection(self) -> None:
            self.store_listbox.selection_clear(0, "end")

        def _toggle_season_range_section(self) -> None:
            enabled = bool(self.include_season_summary.get())
            for index in range(len(self.season_range_row_widgets)):
                self._toggle_season_range_row(index, section_enabled=enabled)

        def _toggle_season_range_row(
            self,
            index: int,
            section_enabled: bool | None = None,
        ) -> None:
            if index >= len(self.season_range_row_widgets):
                return
            if section_enabled is None:
                section_enabled = bool(self.include_season_summary.get())
            row_enabled = section_enabled and bool(self.season_range_enabled_vars[index].get())
            row_widgets = self.season_range_row_widgets[index]
            for widget_index, widget in enumerate(row_widgets):
                if widget_index == 0:
                    self._set_widget_enabled(widget, section_enabled)
                else:
                    self._set_widget_enabled(widget, row_enabled)

        def _set_widget_enabled(self, widget, enabled: bool) -> None:
            state = "normal" if enabled else "disabled"
            if isinstance(widget, ttk.Combobox) and enabled:
                state = "readonly"
            try:
                widget.configure(state=state)
            except tk.TclError:
                pass

        def _include_season_summary(self) -> bool:
            return bool(
                self.include_season_summary.get()
                and any(var.get() for var in self.season_range_enabled_vars)
            )

        def _selected_group_filter(self) -> list[str] | None:
            if not self.group_values:
                return None
            selected_indices = list(self.group_listbox.curselection())
            if not selected_indices:
                return []
            if len(selected_indices) == len(self.group_values):
                return None
            return [self.group_values[index] for index in selected_indices]

        def _sync_hidden_field_after_idle(self, field: str) -> None:
            try:
                self.root.after_idle(lambda field=field: self._sync_hidden_field(field))
            except tk.TclError:
                self._sync_hidden_field(field)

        def _sync_hidden_field(self, field: str) -> None:
            variable = self.hidden_field_vars.get(field)
            variable_selected = False
            if variable is not None:
                try:
                    variable_selected = _selection_value_is_true(variable.get())
                except tk.TclError:
                    variable_selected = False
            widget_selected = False
            check = self.hidden_field_checks.get(field)
            if check is not None:
                try:
                    widget_selected = check.instate(("selected",))
                except tk.TclError:
                    widget_selected = False
            self.hidden_field_selected[field] = variable_selected or widget_selected

        def _selected_hidden_fields(self) -> list[str] | None:
            try:
                self.root.update_idletasks()
            except tk.TclError:
                pass
            return _selected_hidden_fields_from_states(
                self._hidden_field_states(),
                remembered_states=self.hidden_field_selected,
            )

        def _hidden_field_states(self) -> dict[str, tuple[object, bool]]:
            states: dict[str, tuple[object, bool]] = {}
            for field, variable in self.hidden_field_vars.items():
                check = self.hidden_field_checks.get(field)
                widget_selected = False
                if check is not None:
                    try:
                        widget_selected = check.instate(("selected",))
                    except tk.TclError:
                        widget_selected = False
                states[field] = (variable.get(), widget_selected)
            return states

        def _selected_season_filter(self) -> list[str] | None:
            if not self.season_filter_values:
                return None
            selected_indices = list(self.season_filter_listbox.curselection())
            if not selected_indices:
                return []
            if len(selected_indices) == len(self.season_filter_values):
                return None
            return [self.season_filter_values[index] for index in selected_indices]

        def _selected_store_filter(self) -> list[str] | None:
            if not self.store_values:
                return None
            selected_indices = list(self.store_listbox.curselection())
            if not selected_indices:
                return []
            if len(selected_indices) == len(self.store_values):
                return None
            return [self.store_values[index] for index in selected_indices]

        def _selected_season_ranges(self) -> list[SeasonRangeSpec] | None:
            ranges: list[SeasonRangeSpec] = []
            for index, (from_var, to_var) in enumerate(self.season_range_vars, start=1):
                if not self.season_range_enabled_vars[index - 1].get():
                    continue
                range_from = from_var.get().strip()
                range_to = to_var.get().strip()
                label = self.season_range_label_vars[index - 1].get().strip()
                if not range_from and not range_to:
                    continue
                if not range_from or not range_to:
                    raise ValueError(f"Season range {index} must have both start and end selected.")
                if _season_sort_key(range_from) > _season_sort_key(range_to):
                    raise ValueError(f"Season range {index} start must be earlier than or equal to end.")
                ranges.append((label or _season_range_default_label(range_from, range_to), range_from, range_to))
            return ranges or None

        def _generate(self) -> None:
            try:
                skc_file = Path(self.skc_file.get())
                sales_file = Path(self.sales_file.get())
                previous_sales_file = (
                    Path(self.previous_sales_file.get())
                    if self.previous_sales_file.get()
                    else None
                )
                all_sales_file = Path(self.all_sales_file.get()) if self.all_sales_file.get() else None
                skc_filter_file = Path(self.skc_filter_file.get()) if self.skc_filter_file.get() else None
                style_color_tag_file = (
                    Path(self.style_color_tag_file.get())
                    if self.style_color_tag_file.get()
                    else None
                )
                output_dir = Path(self.output_dir.get())
                top_n = int(self.top_n.get())
            except ValueError:
                messagebox.showerror("Invalid input", "Products per section must be a number.")
                return
            try:
                include_season_summary = self._include_season_summary()
                season_ranges = (
                    self._selected_season_ranges()
                    if include_season_summary
                    else None
                )
            except ValueError as exc:
                messagebox.showerror("Invalid input", str(exc))
                return
            selected_groups = self._selected_group_filter()
            selected_hidden_fields = self._selected_hidden_fields()
            selected_seasons = self._selected_season_filter()
            export_scope = self.export_scope.get()
            aggregation_mode = self.aggregation_mode.get()

            if not skc_file.exists() or not sales_file.exists() or not output_dir:
                messagebox.showerror("Missing input", "Please select both input files and an output folder.")
                return
            if all_sales_file is not None and not all_sales_file.exists():
                messagebox.showerror("Missing input", "Selected ALL historical sales file does not exist.")
                return
            if previous_sales_file is not None and not previous_sales_file.exists():
                messagebox.showerror("Missing input", "Selected previous sales file does not exist.")
                return
            if skc_filter_file is not None and not skc_filter_file.exists():
                messagebox.showerror("Missing input", "Selected SKC filter file does not exist.")
                return
            if style_color_tag_file is not None and not style_color_tag_file.exists():
                messagebox.showerror("Missing input", "Selected SKC tag file does not exist.")
                return
            if selected_groups == []:
                messagebox.showerror("Missing input", "Please select at least one ALL group, or choose Select All.")
                return
            if selected_seasons == []:
                messagebox.showerror("Missing input", "Please select at least one season, or choose Select All.")
                return
            try:
                _normalize_season_ranges(season_ranges)
            except ValueError as exc:
                messagebox.showerror("Invalid input", str(exc))
                return
            if export_scope == EXPORT_SCOPE_STORE and str(sales_file) != self.store_source_file:
                self._load_store_options(sales_file)
            if export_scope == EXPORT_SCOPE_STORE and not self.store_values:
                messagebox.showerror("Missing input", "No selectable retail stores were found in the sales file.")
                return
            selected_stores = (
                self._selected_store_filter()
                if export_scope == EXPORT_SCOPE_STORE
                else None
            )
            if export_scope == EXPORT_SCOPE_STORE and selected_stores == []:
                messagebox.showerror("Missing input", "Please select at least one store, or choose Select All.")
                return

            self.generate_button.configure(state="disabled")
            self._append_log("开始生成报告...")
            self._append_log(
                _hidden_field_state_log_text(
                    self._hidden_field_states(),
                    remembered_states=self.hidden_field_selected,
                )
            )
            self._append_log(_hidden_field_log_text(selected_hidden_fields))
            self._append_log(AVERAGE_DISCOUNT_NOTE)

            def worker() -> None:
                try:
                    result = generate_reports(
                        skc_file,
                        sales_file,
                        output_dir,
                        top_n=top_n,
                        include_warehouse=False,
                        progress=lambda msg: self.root.after(0, self._append_log, msg),
                        all_sales_file=all_sales_file,
                        previous_sales_file=previous_sales_file,
                        all_group_filter=selected_groups,
                        season_filter=selected_seasons,
                        export_scope=export_scope,
                        store_filter=selected_stores,
                        skc_filter_file=skc_filter_file,
                        aggregation_mode=aggregation_mode,
                        season_ranges=season_ranges,
                        include_season_summary=include_season_summary,
                        style_color_tag_file=style_color_tag_file,
                        hidden_fields=selected_hidden_fields,
                    )
                    self.root.after(0, self._show_success, result)
                except Exception as exc:
                    details = traceback.format_exc()
                    self.root.after(0, self._show_error, exc, details)

            threading.Thread(target=worker, daemon=True).start()

        def _append_log(self, message: str) -> None:
            timestamp = datetime.now().strftime("%H:%M:%S")
            self.log.configure(state="normal")
            self.log.insert("end", f"[{timestamp}] {message}\n")
            self.log.see("end")
            self.log.configure(state="disabled")

        def _show_success(self, result: ReportResult) -> None:
            self.generate_button.configure(state="normal")
            output_lines: list[str] = []
            if result.workbook_path:
                self._append_log(f"Excel: {result.workbook_path}")
                output_lines.append(f"Excel: {result.workbook_path}")
            if result.national_workbook_path:
                self._append_log(f"National overview: {result.national_workbook_path}")
                output_lines.append(f"National overview: {result.national_workbook_path}")
            if result.region_workbook_paths:
                self._append_log(f"Region workbooks: {len(result.region_workbook_paths)}")
                output_lines.append(f"Region workbooks: {len(result.region_workbook_paths)}")
            self._append_log(f"PDF files: {len(result.pdf_paths)}")
            output_lines.append(f"PDF files: {len(result.pdf_paths)}")
            messagebox.showinfo(
                "Reports generated",
                f"Generated reports for {result.store_count} stores.\n\n" + "\n".join(output_lines),
            )

        def _show_error(self, exc: Exception, details: str) -> None:
            self.generate_button.configure(state="normal")
            self._append_log(details)
            messagebox.showerror("Generation failed", str(exc))

    root = tk.Tk()
    ProductSalesReporterApp(root)
    root.mainloop()


if __name__ == "__main__":
    _run_gui()
