import tempfile
import unittest
from dataclasses import replace
from collections import OrderedDict
from unittest import mock
from pathlib import Path

import openpyxl
from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelImage
from PIL import Image
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

import product_sales_reporter as reporter
from product_sales_reporter import (
    APPLE_LINE,
    AGGREGATION_STYLE_COLOR,
    AGGREGATION_STYLE_COLOR_MULTI_SEASON,
    AGGREGATION_MODE_LABELS,
    PDF_FONT_NAME,
    PDF_PRODUCT_CARDS_PER_PAGE,
    EXPORT_SCOPE_NATIONAL,
    EXPORT_SCOPE_REGION,
    EXPORT_SCOPE_STORE,
    AllProductMetric,
    ProductRecord,
    SeasonSummary,
    SeasonSummaryRow,
    _choose_size_label,
    _default_three_season_ranges,
    _format_metric_value,
    _format_season_discount_percent,
    _filter_enabled_season_ranges,
    _group_filter_from_selection,
    _hidden_field_log_text,
    _format_national_metric_value,
    _national_summary_note_lines,
    _national_other_institution_note,
    _pdf_footer_text,
    _product_card_tag,
    _product_card_tags,
    _product_card_detail_lines,
    _product_card_layout,
    _read_kids_size_headers,
    _display_discount,
    _season_discount_fraction,
    _selected_hidden_fields_from_states,
    _hidden_field_state_log_text,
    _store_summary_text,
    _write_outputs_for_export_scope,
    _write_national_excel_report,
    _write_national_pdf_report,
    _write_product_section,
    _write_season_summary_excel_table,
    aggregate_records_by_style_color,
    all_product_seasons,
    apply_all_product_metrics,
    build_national_report,
    build_season_summary,
    filter_records_by_all_groups,
    filter_records_by_skc,
    filter_records_by_stores,
    _write_region_outputs,
    _wrap_text,
    _write_excel_report,
    apply_style_color_tags,
    build_all_product_season_summary,
    build_store_reports,
    build_store_report,
    extract_skc_images,
    generate_reports,
    parse_sales_period,
    read_skc_filter_file,
    read_style_color_tag_file,
    read_store_options,
    read_other_institution_inventory,
    read_other_institution_inventory_by_skc,
    read_other_institution_sales_records,
    read_warehouse_inventory,
    read_warehouse_inventory_by_skc,
)


class ProductSalesReporterTests(unittest.TestCase):
    def _cell_font_rgb(self, cell) -> str | None:
        color = cell.font.color
        if color is None or color.rgb is None:
            return None
        return str(color.rgb)[-6:]

    def test_parse_sales_period_uses_filename_date_token(self):
        period = parse_sales_period(Path("库存销售-按门店-0601-0605.xls"))

        self.assertEqual(period, "0601-0605")

    def test_read_sales_records_uses_discount_f_and_price_g(self):
        class FakeSheet:
            nrows = 8
            ncols = 20

            def __init__(self):
                self.values = {
                    (7, 0): "SKU1",
                    (7, 1): "C001",
                    (7, 2): "华东区",
                    (7, 5): 7.5,
                    (7, 6): 3600,
                    (7, 12): "26FW",
                    (7, 13): "BA",
                    (7, 14): 4,
                    (7, 15): 2,
                    (7, 16): 33.3,
                    (7, 17): 3,
                    (7, 18): 12,
                    (7, 19): 80,
                }

            def cell_value(self, row, col):
                return self.values.get((row, col), "")

        class FakeWorkbook:
            def sheet_by_index(self, index):
                return FakeSheet()

        with mock.patch.object(reporter.xlrd, "open_workbook", return_value=FakeWorkbook()):
            records = reporter.read_sales_records("库存销售-按门店-0901-0923.xls")

        self.assertEqual(len(records), 1)
        self.assertEqual(records[0].discount, 7.5)
        self.assertEqual(records[0].price, 3600)

    def test_read_all_product_metrics_uses_discount_d_and_price_e(self):
        class FakeSheet:
            nrows = 8
            ncols = 20

            def __init__(self):
                self.values = {
                    (6, 0): "产品编号",
                    (7, 0): "SKU1",
                    (7, 3): 6.8,
                    (7, 4): 5200,
                    (7, 8): "IP组",
                    (7, 10): "26FW",
                    (7, 11): "BA",
                    (7, 12): 9,
                    (7, 13): 3,
                    (7, 16): 88,
                }

            def cell_value(self, row, col):
                return self.values.get((row, col), "")

        class FakeWorkbook:
            def sheet_by_index(self, index):
                return FakeSheet()

        with mock.patch.object(reporter.xlrd, "open_workbook", return_value=FakeWorkbook()):
            metrics = reporter.read_all_product_metrics("ALL-0923.xls")

        self.assertEqual(metrics["SKU1"].discount, 6.8)
        self.assertEqual(metrics["SKU1"].price, 5200)

    def test_build_store_report_ranks_focus_sections_and_kpis(self):
        records = [
            ProductRecord("A", "C001", "华东区", 1000, 20, "26SS", "DR", 5, 3, 60, 500, 10, 67),
            ProductRecord("B", "C001", "华东区", 1200, 30, "26SS", "JA", 9, 1, 10, 900, 2, 18),
            ProductRecord("C", "C001", "华东区", 900, 0, "25FW", "SK", 12, 0, 0, 1, 0, 0),
            ProductRecord("D", "C001", "华东区", 800, 50, "25SS", "TP", 8, 0, 0, 2, 1, 11),
        ]

        report = build_store_report("C001", records, "0601-0605", top_n=2)

        self.assertEqual(report.kpis["SKC数"], 4)
        self.assertEqual(report.kpis["库存"], 34)
        self.assertNotIn("实际库存", report.kpis)
        self.assertEqual(report.kpis["销售"], 4)
        self.assertEqual(_format_metric_value("平均折扣", 1.1), "1.1")
        self.assertIn("已售SKC", report.kpis)
        self.assertIn("未售SKC", report.kpis)
        self.assertNotIn("已售SKC数", report.kpis)
        self.assertNotIn("未售SKC数", report.kpis)
        self.assertNotIn("已售商品数", report.kpis)
        self.assertNotIn("未售商品数", report.kpis)
        self.assertEqual([item.skc for item in report.high_inventory_high_sales], ["A", "B"])
        self.assertEqual([item.skc for item in report.high_inventory_low_sales], ["C", "D"])
        self.assertEqual([item.skc for item in report.all_sold_products], ["A", "B"])
        self.assertEqual([item.skc for item in report.all_unsold_products], ["C", "D"])
        self.assertIn("已售SKC 2 款；未售SKC 2 款", _store_summary_text(report))

    def test_store_report_counts_sold_and_unsold_by_style_color(self):
        records = [
            ProductRecord("A12345678XABC01", "C001", "华东区", 100, 10, "26SS", "DR", 2, 3, 0, 0, 3, 0),
            ProductRecord("B12345678YABC02", "C001", "华东区", 100, 10, "26SS", "DR", 4, 5, 0, 0, 5, 0),
            ProductRecord("C12345678ZABC03", "C001", "华东区", 100, 10, "26SS", "DR", 6, 0, 0, 0, 0, 0),
            ProductRecord("D12345678WABC04", "C001", "华东区", 100, 10, "26SS", "DR", 8, 0, 0, 0, 0, 0),
        ]

        report = build_store_report("C001", records, "0601-0605")

        self.assertEqual(report.kpis["SKC数"], 4)
        self.assertEqual(report.kpis["已售SKC"], 1)
        self.assertEqual(report.kpis["未售SKC"], 1)
        self.assertIn("已售SKC 1 款；未售SKC 1 款", _store_summary_text(report))

    def test_all_product_metrics_discount_overrides_sales_discount(self):
        records = [
            ProductRecord("SKU1", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0),
            ProductRecord("Y12345678ZABC9", "C001", "华东区", 1000, 30, "26SS", "DR", 3, 0, 0, 0, 0, 0),
        ]
        metrics = {
            "SKU1": AllProductMetric(discount=8, historical_cumulative_sales=99, group="GROUP-A", price=100),
            "X12345678AABC0": AllProductMetric(discount=12, historical_cumulative_sales=0, group="GROUP-B", price=200),
        }

        updated = apply_all_product_metrics(records, metrics)
        report = build_store_report("C001", updated, "0601-0605")

        self.assertEqual(updated[0].discount, 8)
        self.assertEqual(updated[1].discount, 12)
        self.assertEqual(updated[0].price, 100)
        self.assertEqual(updated[1].price, 200)
        self.assertEqual(_format_metric_value("平均折扣", report.kpis["平均折扣"]), "11")

    def test_discount_values_for_average_excludes_100_but_keeps_full_price_fallback(self):
        self.assertEqual(reporter._discount_values_for_average([100, 80, 100, 60]), [80, 60])
        self.assertEqual(reporter._discount_values_for_average([100, 100]), [100, 100])

    def test_build_store_report_ignores_full_price_100_in_average_discount(self):
        report = build_store_report(
            "C001",
            [
                ProductRecord("A", "C001", "华东区", 100, 100, "26SS", "DR", 10, 1, 0, 0, 1, 0),
                ProductRecord("B", "C001", "华东区", 200, 80, "26SS", "DR", 10, 0, 0, 0, 0, 0),
                ProductRecord("C", "C001", "华东区", 300, 60, "26SS", "DR", 10, 0, 0, 0, 0, 0),
            ],
            "0601-0605",
        )

        self.assertEqual(report.kpis["平均折扣"], 68)

    def test_all_product_seasons_sorts_season_values(self):
        metrics = {
            "A": AllProductMetric(discount=8, historical_cumulative_sales=1, group="", season="24FW"),
            "B": AllProductMetric(discount=8, historical_cumulative_sales=1, group="", season="17SS"),
            "C": AllProductMetric(discount=8, historical_cumulative_sales=1, group="", season="24SS"),
        }

        self.assertEqual(all_product_seasons(metrics), ["17SS", "24SS", "24FW"])

    def test_build_season_summary_filters_range_and_adds_segment_and_all_totals(self):
        records = [
            ProductRecord("A", "C001", "华东区", 1000, 8, "23SS", "DR", 2, 1, 0, 0, 1, 0, metric_season="23SS"),
            ProductRecord("B", "C001", "华东区", 1000, 6, "24FW", "DR", 3, 2, 0, 0, 2, 0, metric_season="24FW"),
            ProductRecord("C", "C001", "华东区", 1000, 5, "25SS", "DR", 5, 0, 0, 0, 0, 0, metric_season="25SS"),
        ]

        summary = build_season_summary(records, season_from="23SS", season_to="24FW")

        self.assertEqual([row.label for row in summary.detail_rows], ["23SS", "24FW"])
        self.assertEqual(summary.detail_rows[0].inventory, 2)
        self.assertEqual(summary.detail_rows[1].sales, 2)
        self.assertEqual([row.label for row in summary.segment_rows], ["23汇总", "24汇总"])
        self.assertEqual(summary.segment_rows[0].skc_count, 1)
        self.assertEqual(summary.segment_rows[1].skc_count, 1)
        self.assertEqual(summary.all_total.skc_count, 3)
        self.assertEqual(summary.all_total.inventory, 10)

    def test_build_season_summary_ignores_full_price_100_in_average_discount(self):
        summary = build_season_summary(
            [
                ProductRecord("A", "C001", "华东区", 100, 100, "26SS", "DR", 10, 1, 0, 0, 1, 0, metric_season="26SS"),
                ProductRecord("B", "C001", "华东区", 200, 80, "26SS", "DR", 10, 2, 0, 0, 2, 0, metric_season="26SS"),
                ProductRecord("C", "C001", "华东区", 300, 60, "26SS", "DR", 10, 3, 0, 0, 3, 0, metric_season="26SS"),
            ]
        )

        self.assertEqual(summary.detail_rows[0].discount, 68)
        self.assertEqual(summary.all_total.discount, 68)

    def test_build_season_summary_supports_three_custom_ranges_and_detail_rows(self):
        records = [
            ProductRecord("A", "C001", "华东区", 1000, 8, "23SS", "DR", 2, 1, 0, 0, 1, 0, metric_season="23SS"),
            ProductRecord("B", "C001", "华东区", 1000, 6, "24FW", "DR", 3, 2, 0, 0, 2, 0, metric_season="24FW"),
            ProductRecord("C", "C001", "华东区", 1000, 5, "26SS", "DR", 5, 3, 0, 0, 3, 0, metric_season="26SS"),
            ProductRecord("D", "C001", "华东区", 1000, 4, "16FW", "DR", 7, 4, 0, 0, 4, 0, metric_season="16FW"),
        ]

        summary = build_season_summary(
            records,
            season_ranges=[
                ("23SS-24FW汇总", "23SS", "24FW"),
                ("25SS-25FW汇总", "25SS", "25FW"),
                ("26SS-26FW汇总", "26SS", "26FW"),
            ],
        )

        self.assertEqual([row.label for row in summary.detail_rows], ["23SS", "24FW", "26SS"])
        self.assertEqual([(row.label, row.inventory, row.sales) for row in summary.segment_rows], [
            ("23SS-24FW汇总", 5, 3),
            ("25SS-25FW汇总", 0, 0),
            ("26SS-26FW汇总", 5, 3),
        ])
        self.assertEqual(summary.all_total.inventory, 17)

    def test_build_all_product_season_summary_uses_all_file_inventory_sales(self):
        metrics = {
            "SKU21": AllProductMetric(
                discount=20,
                historical_cumulative_sales=100,
                group="成衣",
                season="21SS",
                inventory=8,
                sales=2,
            ),
            "SKU24": AllProductMetric(
                discount=30,
                historical_cumulative_sales=200,
                group="成衣",
                season="24SS",
                inventory=6,
                sales=4,
            ),
            "SKU26": AllProductMetric(
                discount=10,
                historical_cumulative_sales=300,
                group="鞋",
                season="26FW",
                inventory=10,
                sales=5,
            ),
        }

        summary = build_all_product_season_summary(
            metrics,
            selected_groups={"成衣"},
            season_ranges=[
                ("21SS-23FW汇总", "21SS", "23FW"),
                ("24SS-25FW汇总", "24SS", "25FW"),
                ("26汇总", "26SS", "26FW"),
            ],
        )

        self.assertEqual([row.label for row in summary.detail_rows], ["21SS", "24SS"])
        self.assertEqual(summary.detail_rows[0].inventory, 8)
        self.assertEqual(summary.detail_rows[0].sales, 2)
        self.assertEqual(summary.detail_rows[0].historical_cumulative_sales, 100)
        self.assertEqual([(row.label, row.inventory, row.sales) for row in summary.segment_rows], [
            ("21SS-23FW汇总", 8, 2),
            ("24SS-25FW汇总", 6, 4),
            ("26汇总", 0, 0),
        ])
        self.assertEqual(summary.all_total.inventory, 14)

    def test_build_all_product_season_summary_counts_only_inventory_positive_skc(self):
        metrics = {
            "SKU21": AllProductMetric(
                discount=20,
                historical_cumulative_sales=100,
                group="成衣",
                season="21SS",
                inventory=8,
                sales=2,
            ),
            "SKU22": AllProductMetric(
                discount=30,
                historical_cumulative_sales=120,
                group="成衣",
                season="21SS",
                inventory=0,
                sales=1,
            ),
            "SKU24": AllProductMetric(
                discount=10,
                historical_cumulative_sales=50,
                group="成衣",
                season="24SS",
                inventory=0,
                sales=0,
            ),
        }

        summary = build_all_product_season_summary(
            metrics,
            selected_groups={"成衣"},
            season_ranges=[
                ("21SS-23FW汇总", "21SS", "23FW"),
                ("24SS-25FW汇总", "24SS", "25FW"),
            ],
        )

        self.assertEqual([row.label for row in summary.detail_rows], ["21SS", "24SS"])
        self.assertEqual([row.skc_count for row in summary.detail_rows], [1, 0])
        self.assertEqual([row.skc_count for row in summary.segment_rows], [1, 0])
        self.assertEqual(summary.all_total.skc_count, 1)

    def test_build_all_product_season_summary_can_use_sales_file_period_sales(self):
        metrics = {
            "SKU21": AllProductMetric(
                discount=20,
                historical_cumulative_sales=100,
                group="成衣",
                season="21SS",
                inventory=8,
                sales=99,
            ),
            "SKU24": AllProductMetric(
                discount=30,
                historical_cumulative_sales=200,
                group="成衣",
                season="24SS",
                inventory=6,
                sales=88,
            ),
        }
        sales_records = [
            ProductRecord("SKU21", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 3, 0, 0, 3, 0),
            ProductRecord("SKU21", "C002", "华北区", 1000, 20, "26SS", "DR", 1, 4, 0, 0, 4, 0),
        ]

        summary = build_all_product_season_summary(
            metrics,
            selected_groups={"成衣"},
            period_sales_records=sales_records,
            season_ranges=[
                ("21SS-23FW汇总", "21SS", "23FW"),
                ("24SS-25FW汇总", "24SS", "25FW"),
            ],
        )

        self.assertEqual(summary.detail_rows[0].inventory, 8)
        self.assertEqual(summary.detail_rows[0].sales, 7)
        self.assertEqual(summary.detail_rows[0].historical_cumulative_sales, 100)
        self.assertEqual(summary.detail_rows[1].inventory, 6)
        self.assertEqual(summary.detail_rows[1].sales, 0)
        self.assertEqual([(row.label, row.sales) for row in summary.segment_rows], [
            ("21SS-23FW汇总", 7),
            ("24SS-25FW汇总", 0),
        ])

    def test_build_all_product_season_summary_uses_price_weighted_discount_from_metrics(self):
        metrics = {
            "SKU21": AllProductMetric(
                discount=20,
                historical_cumulative_sales=100,
                group="成衣",
                season="21SS",
                inventory=8,
                sales=2,
                price=100,
            ),
            "SKU22": AllProductMetric(
                discount=40,
                historical_cumulative_sales=120,
                group="成衣",
                season="21SS",
                inventory=2,
                sales=1,
                price=300,
            ),
        }

        summary = build_all_product_season_summary(
            metrics,
            season_ranges=[
                ("21SS汇总", "21SS", "21SS"),
            ],
        )

        self.assertAlmostEqual(summary.detail_rows[0].discount, 28.571428, places=3)
        self.assertAlmostEqual(summary.all_total.discount, 28.571428, places=3)

    def test_build_all_product_season_summary_defaults_to_season_range_labels(self):
        metrics = {
            "SKU21": AllProductMetric(season="21SS", inventory=8, sales=2, discount=20, historical_cumulative_sales=100),
            "SKU23": AllProductMetric(season="23FW", inventory=1, sales=1, discount=10, historical_cumulative_sales=10),
            "SKU24": AllProductMetric(season="24SS", inventory=6, sales=4, discount=30, historical_cumulative_sales=200),
            "SKU25": AllProductMetric(season="25FW", inventory=2, sales=0, discount=40, historical_cumulative_sales=20),
            "SKU26": AllProductMetric(season="26FW", inventory=10, sales=5, discount=10, historical_cumulative_sales=300),
        }

        summary = build_all_product_season_summary(metrics)

        self.assertEqual(
            [row.label for row in summary.segment_rows],
            ["21SS-23FW汇总", "24SS-25FW汇总", "26汇总"],
        )

    def test_default_three_season_ranges_use_editable_business_labels(self):
        seasons = [
            "17SS",
            "21SS",
            "23FW",
            "24SS",
            "25FW",
            "26SS",
            "26FW",
        ]

        self.assertEqual(_default_three_season_ranges(seasons), [
            ("21SS-23FW汇总", "21SS", "23FW"),
            ("24SS-25FW汇总", "24SS", "25FW"),
            ("26汇总", "26SS", "26FW"),
        ])

    def test_filter_enabled_season_ranges_hides_selected_ranges(self):
        ranges = [
            ("21SS-23FW汇总", "21SS", "23FW"),
            ("24SS-25FW汇总", "24SS", "25FW"),
            ("26汇总", "26SS", "26FW"),
        ]

        self.assertEqual(
            _filter_enabled_season_ranges(ranges, [True, False, True]),
            [
                ("21SS-23FW汇总", "21SS", "23FW"),
                ("26汇总", "26SS", "26FW"),
            ],
        )
        self.assertEqual(_filter_enabled_season_ranges(ranges, [False, False, False]), [])
        self.assertEqual(_filter_enabled_season_ranges(ranges, None), ranges)

    def test_style_color_aggregation_preserves_all_seasons_for_summary(self):
        records = [
            ProductRecord("X12345678AABCB1", "C001", "华东区", 1000, 8, "26SS", "DR", 2, 1, 0, 0, 1, 0),
            ProductRecord("X12345678AABCC1", "C001", "华东区", 1000, 7, "26SS", "DR", 4, 2, 0, 0, 2, 0),
        ]
        metrics = {
            "X12345678AABCB1": AllProductMetric(discount=8, historical_cumulative_sales=10, group="G", season="23SS"),
            "X12345678AABCC1": AllProductMetric(discount=7, historical_cumulative_sales=5, group="G", season="24FW"),
        }

        aggregated = aggregate_records_by_style_color(apply_all_product_metrics(records, metrics), metrics)
        summary = build_season_summary(
            aggregated,
            season_ranges=[
                ("23SS-24FW汇总", "23SS", "24FW"),
                ("25SS-26FW汇总", "25SS", "26FW"),
            ],
        )

        self.assertEqual(aggregated[0].season, "B1, C1")
        self.assertEqual(aggregated[0].metric_season, "23SS, 24FW")
        self.assertEqual([row.label for row in summary.detail_rows], ["23SS", "24FW"])
        self.assertEqual(summary.detail_rows[0].inventory, 2)
        self.assertEqual(summary.detail_rows[1].sales, 2)
        self.assertEqual(summary.segment_rows[0].inventory, 6)
        self.assertEqual(summary.segment_rows[0].sales, 3)
        self.assertEqual(summary.detail_rows[0].historical_cumulative_sales, 10)
        self.assertEqual(summary.detail_rows[1].historical_cumulative_sales, 5)
        self.assertAlmostEqual(summary.segment_rows[0].historical_sell_through, 15 / (15 + 6) * 100)

    def test_kids_group_uses_kids_size_inventory_and_sets_tag(self):
        records = [
            ProductRecord(
                "SKU1",
                "C001",
                "华东区",
                1000,
                20,
                "26SS",
                "DR",
                9,
                1,
                0,
                0,
                1,
                0,
                (("36 XS", 2), ("38 S", 3), ("40 M", 4)),
                kids_size_inventory=(("6", 2), ("8", 3), ("10", 4)),
            ),
        ]
        metrics = {
            "SKU1": AllProductMetric(
                discount=8,
                historical_cumulative_sales=99,
                group="26SS-KIDS",
            )
        }

        updated = apply_all_product_metrics(records, metrics)

        self.assertTrue(updated[0].is_kids)
        self.assertEqual(updated[0].size_inventory, (("6", 2), ("8", 3), ("10", 4)))
        self.assertEqual(_product_card_tag(updated[0]), "KIDS")

    def test_product_card_tags_support_kids_ip_and_dellalo_groups(self):
        records = [
            ProductRecord("SKU1", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0),
        ]
        metrics = {
            "SKU1": AllProductMetric(
                discount=8,
                historical_cumulative_sales=99,
                group="26SS-KIDS IP delllalo",
            )
        }

        updated = apply_all_product_metrics(records, metrics)
        tags = _product_card_tags(updated[0])

        self.assertEqual([tag.label for tag in tags], ["KIDS", "IP", "DellaLo"])
        self.assertEqual([tag.color for tag in tags], ["34C759", "1F1F1F", "FF2D55"])

    def test_style_color_tag_file_marks_matching_product_cards(self):
        records = [
            ProductRecord("X12345678AABCB1", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0),
            ProductRecord("X87654321AZZZB1", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0),
        ]

        tagged = apply_style_color_tags(
            records,
            {"12345678ABC": "重点款", "87654321ZZZ": "新品"},
            "",
        )

        self.assertEqual(tagged[0].custom_tag_label, "重点款")
        self.assertEqual(tagged[1].custom_tag_label, "新品")
        tags = _product_card_tags(tagged[0])
        self.assertEqual(tags[-1].label, "重点款")
        self.assertEqual(tags[-1].color, "8B1A1A")

    def test_style_color_tag_survives_style_color_aggregation(self):
        records = [
            ProductRecord("X12345678AABCB1", "C001", "华东区", 1000, 8, "26SS", "DR", 2, 1, 0, 0, 1, 0),
            ProductRecord("X12345678AABCC1", "C001", "华东区", 1000, 7, "26SS", "DR", 4, 2, 0, 0, 2, 0),
        ]

        tagged = apply_style_color_tags(records, {"12345678ABC"}, "推广款")
        aggregated = aggregate_records_by_style_color(tagged, {})

        self.assertEqual(aggregated[0].skc, "12345678ABC")
        self.assertEqual(aggregated[0].custom_tag_label, "推广款")
        self.assertEqual(_product_card_tags(aggregated[0])[-1].label, "推广款")

    def test_style_color_tag_file_mapping_survives_style_color_aggregation(self):
        records = [
            ProductRecord("X12345678AABCB1", "C001", "华东区", 1000, 8, "26SS", "DR", 2, 1, 0, 0, 1, 0),
            ProductRecord("X12345678AABCC1", "C001", "华东区", 1000, 7, "26SS", "DR", 4, 2, 0, 0, 2, 0),
        ]

        aggregated = aggregate_records_by_style_color(records, {})
        tagged = apply_style_color_tags(aggregated, {"12345678ABC": "重点款"}, "")

        self.assertEqual(tagged[0].skc, "12345678ABC")
        self.assertEqual(tagged[0].included_skc, ("X12345678AABCB1", "X12345678AABCC1"))
        self.assertEqual(tagged[0].custom_tag_label, "重点款")

    def test_filter_records_by_all_groups_uses_exact_and_style_color_match(self):
        records = [
            ProductRecord("SKU1", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0),
            ProductRecord("Y12345678ZABC9", "C001", "华东区", 1000, 30, "26SS", "DR", 3, 0, 0, 0, 0, 0),
            ProductRecord("SKU3", "C001", "华东区", 1000, 30, "26SS", "DR", 3, 0, 0, 0, 0, 0),
        ]
        metrics = {
            "SKU1": AllProductMetric(discount=8, historical_cumulative_sales=99, group="GROUP-A"),
            "X12345678AABC0": AllProductMetric(discount=12, historical_cumulative_sales=0, group="GROUP-B"),
            "SKU3": AllProductMetric(discount=12, historical_cumulative_sales=0, group="GROUP-C"),
        }

        self.assertEqual(filter_records_by_all_groups(records, metrics, None), records)
        filtered = filter_records_by_all_groups(records, metrics, {"GROUP-B", "GROUP-C"})

        self.assertEqual([record.skc for record in filtered], ["Y12345678ZABC9", "SKU3"])

    def test_filter_records_by_stores_uses_canonical_store_codes(self):
        records = [
            ProductRecord("SKU1", "C878", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0),
            ProductRecord("SKU2", "C87C", "华东区", 1000, 20, "26SS", "DR", 3, 1, 0, 0, 1, 0),
            ProductRecord("SKU3", "C899", "京津区", 1000, 20, "26SS", "DR", 4, 1, 0, 0, 1, 0),
        ]

        self.assertEqual(filter_records_by_stores(records, None), records)
        filtered = filter_records_by_stores(records, {"C878"})

        self.assertEqual([record.skc for record in filtered], ["SKU1", "SKU2"])

    def test_read_store_options_uses_canonical_store_codes_in_sales_order(self):
        records = [
            ProductRecord("SKU1", "C878", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0),
            ProductRecord("SKU2", "C87C", "华东区", 1000, 20, "26SS", "DR", 3, 1, 0, 0, 1, 0),
            ProductRecord("SKU3", "C899", "京津区", 1000, 20, "26SS", "DR", 4, 1, 0, 0, 1, 0),
            ProductRecord("SKU4", "C848", "西南区", 1000, 20, "26SS", "DR", 5, 1, 0, 0, 1, 0),
            ProductRecord("SKU5", "C638", "西南区", 1000, 20, "26SS", "DR", 6, 1, 0, 0, 1, 0),
        ]

        with mock.patch.object(reporter, "read_sales_records", return_value=records):
            stores = read_store_options("dummy.xls")

        self.assertEqual(stores, ["C878", "C899", "C638"])

    def test_read_skc_filter_file_reads_column_a_and_skips_header(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "skc_filter.xlsx"
            wb = Workbook()
            ws = wb.active
            ws["A1"] = "SKC"
            ws["A2"] = "SKU1"
            ws["B2"] = "ignored"
            ws["A3"] = ""
            ws["A4"] = "SKU2"
            wb.save(path)

            skc_filter = read_skc_filter_file(path)

            self.assertEqual(skc_filter, {"SKU1", "SKU2"})

    def test_read_style_color_tag_file_reads_column_a_and_normalizes_values(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "style_color_tags.xlsx"
            wb = Workbook()
            ws = wb.active
            ws["A1"] = "SKC"
            ws["B1"] = "Tag"
            ws["A2"] = "12345678 ABC"
            ws["B2"] = "重点款"
            ws["A3"] = "X87654321AZZZB1"
            ws["B3"] = "新品"
            ws["A4"] = "X22222222AAAAA1"
            ws["B4"] = ""
            wb.save(path)

            style_color_tags = read_style_color_tag_file(path)

            self.assertEqual(
                style_color_tags,
                {"12345678ABC": "重点款", "87654321ZZZ": "新品"},
            )

    def test_filter_records_by_skc_uses_exact_and_style_color_match(self):
        records = [
            ProductRecord("SKU1", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0),
            ProductRecord("Y12345678ZABC9", "C001", "华东区", 1000, 20, "26SS", "DR", 3, 1, 0, 0, 1, 0),
            ProductRecord("SKU3", "C001", "华东区", 1000, 20, "26SS", "DR", 4, 1, 0, 0, 1, 0),
        ]

        self.assertEqual(filter_records_by_skc(records, None), records)
        filtered = filter_records_by_skc(records, {"SKU1", "X12345678AABC0"})

        self.assertEqual([record.skc for record in filtered], ["SKU1", "Y12345678ZABC9"])

    def test_style_color_aggregation_merges_records_and_excludes_defects_from_discount_label(self):
        records = [
            ProductRecord("X12345678AABCB1", "C001", "华东区", 1000, 8, "26SS", "DR", 2, 1, 0, 0, 1, 0, (("36 XS", 2),)),
            ProductRecord("X12345678AABCB1X", "C001", "华东区", 1000, 3, "26SS", "DR", 3, 0, 0, 0, 0, 0, (("38 S", 3),)),
            ProductRecord("X12345678AABCC1", "C001", "华东区", 1000, 7, "26SS", "DR", 4, 2, 0, 0, 2, 0, (("40 M", 4),)),
            ProductRecord("X12345678AABC0", "C001", "华东区", 1000, 100, "26SS", "DR", 0, 0, 0, 0, 0, 0),
            ProductRecord("X87654321AZZZB1", "C001", "华东区", 900, 6, "26SS", "DR", 5, 1, 0, 0, 1, 0),
        ]
        metrics = {
            "X12345678AABCB1": AllProductMetric(discount=8, historical_cumulative_sales=10, group="G"),
            "X12345678AABCB1X": AllProductMetric(discount=3, historical_cumulative_sales=1, group="G"),
            "X12345678AABCC1": AllProductMetric(discount=7, historical_cumulative_sales=5, group="G"),
            "X12345678AABC0": AllProductMetric(discount=100, historical_cumulative_sales=0, group="G"),
        }

        aggregated = aggregate_records_by_style_color(records, metrics)

        self.assertEqual(AGGREGATION_STYLE_COLOR, "style_color")
        self.assertEqual([record.skc for record in aggregated], ["12345678ABC", "87654321ZZZ"])
        first = aggregated[0]
        self.assertEqual(first.inventory, 9)
        self.assertEqual(first.sales, 3)
        self.assertEqual(first.season, "B1, C1")
        self.assertEqual(first.season_codes, ("B1", "C1"))
        self.assertEqual(first.included_skc, ("X12345678AABCB1", "X12345678AABCB1X", "X12345678AABCC1", "X12345678AABC0"))
        self.assertEqual(first.discount_label, "8, 7")
        self.assertAlmostEqual(first.discount, 7.3333333333, places=4)
        self.assertEqual(first.size_inventory, (("36 XS", 2), ("38 S", 3), ("40 M", 4)))

    def test_generate_reports_applies_style_color_aggregation_before_output(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            skc_path = tmp_path / "skc.xlsx"
            sales_path = tmp_path / "sales_0601-0605.xls"
            all_path = tmp_path / "ALL.xls"
            tag_path = tmp_path / "style_color_tags.xlsx"
            output_dir = tmp_path / "out"
            skc_path.write_text("placeholder")
            sales_path.write_text("placeholder")
            all_path.write_text("placeholder")
            tag_path.write_text("placeholder")
            records = [
                ProductRecord("X12345678AABCB1", "C001", "华东区", 1000, 8, "26SS", "DR", 2, 1, 0, 0, 1, 0),
                ProductRecord("X12345678AABCC1", "C001", "华东区", 1000, 7, "26SS", "DR", 4, 2, 0, 0, 2, 0),
            ]
            other_records = [
                ProductRecord("X12345678AABCB1", "其他机构", "其他机构", 1000, 8, "26SS", "DR", 0, 4, 0, 0, 4, 0),
            ]
            metrics = {
                "X12345678AABCB1": AllProductMetric(discount=8, historical_cumulative_sales=10, group="G"),
                "X12345678AABCC1": AllProductMetric(discount=7, historical_cumulative_sales=5, group="G"),
            }
            captured = {}

            def capture_outputs(output_path, reports, national_report, images, period, export_scope, **kwargs):
                captured["reports"] = reports
                captured["national"] = national_report
                return None, [], [], None, None

            with mock.patch.object(reporter, "read_sales_records", return_value=records), \
                mock.patch.object(reporter, "read_other_institution_sales_records", return_value=other_records), \
                mock.patch.object(reporter, "read_all_product_metrics", return_value=metrics), \
                mock.patch.object(reporter, "read_style_color_tag_file", return_value={"12345678ABC": "重点款"}), \
                mock.patch.object(reporter, "read_warehouse_inventory_by_skc", return_value={"12345678ABC": 9}), \
                mock.patch.object(reporter, "read_other_institution_inventory_by_skc", return_value={"12345678ABC": 4}), \
                mock.patch.object(reporter, "extract_skc_images", return_value={}) as extract_mock, \
                mock.patch.object(reporter, "_write_outputs_for_export_scope", side_effect=capture_outputs):
                result = generate_reports(
                    skc_path,
                    sales_path,
                    output_dir,
                    all_sales_file=all_path,
                    aggregation_mode=AGGREGATION_STYLE_COLOR,
                    style_color_tag_file=tag_path,
                )

            self.assertEqual(result.store_count, 1)
            report_record = captured["reports"][0].records[0]
            self.assertEqual(report_record.skc, "12345678ABC")
            self.assertEqual(report_record.sales, 3)
            self.assertEqual(report_record.season, "B1, C1")
            self.assertEqual(report_record.custom_tag_label, "重点款")
            self.assertEqual(captured["national"].sold_products[0].skc, "12345678ABC")
            self.assertEqual(captured["national"].sold_products[0].sales, 7)
            self.assertEqual(captured["national"].sold_products[0].warehouse_inventory, 9)
            self.assertEqual(captured["national"].sold_products[0].other_inventory, 4)
            self.assertEqual(captured["national"].warehouse_inventory, 9)
            self.assertEqual(captured["national"].other_institution_inventory, 4)
            self.assertEqual(captured["national"].kpis["销售"], 7)
            self.assertIn("其他机构", [report.store for report in captured["national"].store_reports])
            self.assertEqual(extract_mock.call_args.kwargs["wanted_skc"], {"12345678ABC"})
            self.assertEqual(
                extract_mock.call_args.kwargs["image_sources"]["12345678ABC"],
                ("X12345678AABCB1", "X12345678AABCC1"),
            )

    def test_generate_reports_style_color_multi_season_keeps_only_multi_season_products(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            skc_path = tmp_path / "skc.xlsx"
            sales_path = tmp_path / "sales_0601-0605.xls"
            all_path = tmp_path / "ALL.xls"
            output_dir = tmp_path / "out"
            skc_path.write_text("placeholder")
            sales_path.write_text("placeholder")
            all_path.write_text("placeholder")
            records = [
                ProductRecord("X12345678AABCB1", "C001", "华东区", 1000, 8, "26SS", "DR", 2, 1, 0, 0, 1, 0),
                ProductRecord("X12345678AABCC1", "C001", "华东区", 1000, 7, "26SS", "DR", 4, 2, 0, 0, 2, 0),
                ProductRecord("X87654321AZZZB1", "C001", "华东区", 900, 6, "26SS", "DR", 5, 1, 0, 0, 1, 0),
            ]
            metrics = {
                "X12345678AABCB1": AllProductMetric(discount=8, historical_cumulative_sales=10, group="G", season="26SS"),
                "X12345678AABCC1": AllProductMetric(discount=7, historical_cumulative_sales=5, group="G", season="26FW"),
                "X87654321AZZZB1": AllProductMetric(discount=6, historical_cumulative_sales=4, group="G", season="26SS"),
            }
            captured = {}

            def capture_outputs(output_path, reports, national_report, images, period, export_scope, **kwargs):
                captured["reports"] = reports
                captured["national"] = national_report
                return None, [], [], None, None

            with mock.patch.object(reporter, "read_sales_records", return_value=records), \
                mock.patch.object(reporter, "read_other_institution_sales_records", return_value=[]), \
                mock.patch.object(reporter, "read_all_product_metrics", return_value=metrics), \
                mock.patch.object(reporter, "read_warehouse_inventory_by_skc", return_value={"12345678ABC": 9, "87654321ZZZ": 99}), \
                mock.patch.object(reporter, "read_other_institution_inventory_by_skc", return_value={"12345678ABC": 4, "87654321ZZZ": 88}), \
                mock.patch.object(reporter, "extract_skc_images", return_value={}) as extract_mock, \
                mock.patch.object(reporter, "_write_outputs_for_export_scope", side_effect=capture_outputs):
                result = generate_reports(
                    skc_path,
                    sales_path,
                    output_dir,
                    all_sales_file=all_path,
                    aggregation_mode=AGGREGATION_STYLE_COLOR_MULTI_SEASON,
                )

            self.assertEqual(AGGREGATION_MODE_LABELS[AGGREGATION_STYLE_COLOR_MULTI_SEASON], "按款号+颜色汇总（仅显示同款色，出现多季节）")
            self.assertEqual(result.store_count, 1)
            self.assertEqual([record.skc for record in captured["reports"][0].records], ["12345678ABC"])
            report_record = captured["reports"][0].records[0]
            self.assertEqual(report_record.season_codes, ("B1", "C1"))
            self.assertEqual(report_record.sales, 3)
            self.assertEqual(captured["national"].kpis["SKC数"], 1)
            self.assertEqual(captured["national"].warehouse_inventory, 9)
            self.assertEqual(captured["national"].other_institution_inventory, 4)
            self.assertEqual(extract_mock.call_args.kwargs["wanted_skc"], {"12345678ABC"})

    def test_generate_reports_style_color_multi_season_store_export_filters_each_store(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            skc_path = tmp_path / "skc.xlsx"
            sales_path = tmp_path / "sales_0601-0605.xls"
            all_path = tmp_path / "ALL.xls"
            output_dir = tmp_path / "out"
            skc_path.write_text("placeholder")
            sales_path.write_text("placeholder")
            all_path.write_text("placeholder")
            records = [
                ProductRecord("X12345678AABCB1", "C001", "华东区", 1000, 8, "26SS", "DR", 2, 1, 0, 0, 1, 0),
                ProductRecord("X12345678AABCB1", "C002", "华东区", 1000, 8, "26SS", "DR", 3, 1, 0, 0, 1, 0),
                ProductRecord("X12345678AABCC1", "C002", "华东区", 1000, 7, "26SS", "DR", 4, 2, 0, 0, 2, 0),
            ]
            metrics = {
                "X12345678AABCB1": AllProductMetric(discount=8, historical_cumulative_sales=10, group="G", season="26SS"),
                "X12345678AABCC1": AllProductMetric(discount=7, historical_cumulative_sales=5, group="G", season="26FW"),
            }
            captured = {}

            def capture_outputs(output_path, reports, national_report, images, period, export_scope, **kwargs):
                captured["reports"] = reports
                return None, [], [], None, None

            with mock.patch.object(reporter, "read_sales_records", return_value=records), \
                mock.patch.object(reporter, "read_other_institution_sales_records", return_value=[]), \
                mock.patch.object(reporter, "read_all_product_metrics", return_value=metrics), \
                mock.patch.object(reporter, "read_warehouse_inventory_by_skc", return_value={}), \
                mock.patch.object(reporter, "read_other_institution_inventory_by_skc", return_value={}), \
                mock.patch.object(reporter, "extract_skc_images", return_value={}), \
                mock.patch.object(reporter, "_write_outputs_for_export_scope", side_effect=capture_outputs):
                result = generate_reports(
                    skc_path,
                    sales_path,
                    output_dir,
                    all_sales_file=all_path,
                    export_scope=EXPORT_SCOPE_STORE,
                    aggregation_mode=AGGREGATION_STYLE_COLOR_MULTI_SEASON,
                )

            self.assertEqual(result.store_count, 1)
            self.assertEqual([report.store for report in captured["reports"]], ["C002"])
            self.assertEqual([record.skc for record in captured["reports"][0].records], ["12345678ABC"])
            self.assertEqual(captured["reports"][0].records[0].season_codes, ("B1", "C1"))

    def test_generate_reports_filters_by_all_column_k_season(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            skc_path = tmp_path / "skc.xlsx"
            sales_path = tmp_path / "sales_0601-0605.xls"
            all_path = tmp_path / "ALL.xls"
            output_dir = tmp_path / "out"
            skc_path.write_text("placeholder")
            sales_path.write_text("placeholder")
            all_path.write_text("placeholder")
            records = [
                ProductRecord("SKU21", "C001", "华东区", 1000, 8, "26SS", "DR", 2, 1, 0, 0, 1, 0),
                ProductRecord("SKU22", "C001", "华东区", 1000, 7, "26SS", "DR", 4, 2, 0, 0, 2, 0),
            ]
            metrics = {
                "SKU21": AllProductMetric(discount=8, historical_cumulative_sales=10, group="G", season="21SS"),
                "SKU22": AllProductMetric(discount=7, historical_cumulative_sales=5, group="G", season="22SS"),
            }
            captured = {}

            def capture_outputs(output_path, reports, national_report, images, period, export_scope, **kwargs):
                captured["reports"] = reports
                captured["national"] = national_report
                return None, [], [], None, None

            with mock.patch.object(reporter, "read_sales_records", return_value=records), \
                mock.patch.object(reporter, "read_other_institution_sales_records", return_value=[]), \
                mock.patch.object(reporter, "read_all_product_metrics", return_value=metrics), \
                mock.patch.object(reporter, "read_warehouse_inventory_by_skc", return_value={}) as warehouse_mock, \
                mock.patch.object(reporter, "read_other_institution_inventory_by_skc", return_value={}) as other_inventory_mock, \
                mock.patch.object(reporter, "extract_skc_images", return_value={}), \
                mock.patch.object(reporter, "_write_outputs_for_export_scope", side_effect=capture_outputs):
                generate_reports(
                    skc_path,
                    sales_path,
                    output_dir,
                    all_sales_file=all_path,
                    season_filter={"21SS"},
                )

            self.assertEqual([record.skc for record in captured["reports"][0].records], ["SKU21"])
            self.assertEqual(captured["national"].kpis["SKC数"], 1)
            self.assertEqual(captured["national"].kpis["销售"], 1)
            self.assertEqual(warehouse_mock.call_args.args[4], {"21SS"})
            self.assertEqual(other_inventory_mock.call_args.args[4], {"21SS"})

    def test_generate_reports_uses_sales_file_sales_for_national_season_summary(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            skc_path = tmp_path / "skc.xlsx"
            sales_path = tmp_path / "sales_0601-0605.xls"
            all_path = tmp_path / "ALL.xls"
            output_dir = tmp_path / "out"
            skc_path.write_text("placeholder")
            sales_path.write_text("placeholder")
            all_path.write_text("placeholder")
            records = [
                ProductRecord("SKU21", "C001", "华东区", 1000, 8, "26SS", "DR", 2, 3, 0, 0, 3, 0),
            ]
            metrics = {
                "SKU21": AllProductMetric(
                    discount=8,
                    historical_cumulative_sales=100,
                    group="成衣",
                    season="21SS",
                    inventory=8,
                    sales=99,
                ),
            }
            captured = {}

            def capture_outputs(output_path, reports, national_report, images, period, export_scope, **kwargs):
                captured["national"] = national_report
                return None, [], [], None, None

            with mock.patch.object(reporter, "read_sales_records", return_value=records), \
                mock.patch.object(reporter, "read_other_institution_sales_records", return_value=[]), \
                mock.patch.object(reporter, "read_all_product_metrics", return_value=metrics), \
                mock.patch.object(reporter, "read_warehouse_inventory_by_skc", return_value={}), \
                mock.patch.object(reporter, "read_other_institution_inventory_by_skc", return_value={}), \
                mock.patch.object(reporter, "extract_skc_images", return_value={}), \
                mock.patch.object(reporter, "_write_outputs_for_export_scope", side_effect=capture_outputs):
                generate_reports(
                    skc_path,
                    sales_path,
                    output_dir,
                    all_sales_file=all_path,
                )

            summary = captured["national"].season_summary
            self.assertEqual(summary.detail_rows[0].label, "21SS")
            self.assertEqual(summary.detail_rows[0].inventory, 8)
            self.assertEqual(summary.detail_rows[0].sales, 3)
            self.assertEqual(summary.detail_rows[0].historical_cumulative_sales, 100)
            self.assertEqual(summary.all_total.sales, 3)
            self.assertEqual(summary.all_total.historical_cumulative_sales, 100)

    def test_generate_reports_can_hide_national_season_summary(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            skc_path = tmp_path / "skc.xlsx"
            sales_path = tmp_path / "sales_0601-0605.xls"
            all_path = tmp_path / "ALL.xls"
            output_dir = tmp_path / "out"
            skc_path.write_text("placeholder")
            sales_path.write_text("placeholder")
            all_path.write_text("placeholder")
            records = [
                ProductRecord("SKU21", "C001", "华东区", 1000, 8, "26SS", "DR", 2, 3, 0, 0, 3, 0),
            ]
            metrics = {
                "SKU21": AllProductMetric(
                    discount=8,
                    historical_cumulative_sales=100,
                    group="成衣",
                    season="21SS",
                    inventory=8,
                    sales=99,
                ),
            }
            captured = {}

            def capture_outputs(output_path, reports, national_report, images, period, export_scope, **kwargs):
                captured["national"] = national_report
                captured["kwargs"] = kwargs
                return None, [], [], None, None

            with mock.patch.object(reporter, "read_sales_records", return_value=records), \
                mock.patch.object(reporter, "read_other_institution_sales_records", return_value=[]), \
                mock.patch.object(reporter, "read_all_product_metrics", return_value=metrics), \
                mock.patch.object(reporter, "read_warehouse_inventory_by_skc", return_value={}), \
                mock.patch.object(reporter, "read_other_institution_inventory_by_skc", return_value={}), \
                mock.patch.object(reporter, "extract_skc_images", return_value={}), \
                mock.patch.object(reporter, "_write_outputs_for_export_scope", side_effect=capture_outputs):
                generate_reports(
                    skc_path,
                    sales_path,
                    output_dir,
                    all_sales_file=all_path,
                    include_season_summary=False,
                )

            self.assertIsNone(captured["national"].season_summary)
            self.assertFalse(captured["kwargs"]["include_season_summary"])

    def test_generate_reports_applies_optional_previous_period_comparison(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            skc_path = tmp_path / "skc.xlsx"
            sales_path = tmp_path / "sales_0710-0726.xls"
            previous_sales_path = tmp_path / "sales_0624-0710.xls"
            all_path = tmp_path / "ALL.xls"
            output_dir = tmp_path / "out"
            for path in (skc_path, sales_path, previous_sales_path, all_path):
                path.write_text("placeholder")

            current_records = [
                ProductRecord("SKU1", "C001", "华东区", 1000, 8, "26SS", "DR", 12, 5, 0, 0, 5, 0),
            ]
            previous_records = [
                ProductRecord("SKU1", "C001", "华东区", 1000, 8, "26SS", "DR", 9, 2, 0, 0, 2, 0),
                ProductRecord("SKU1", "C002", "华东区", 1000, 8, "26SS", "DR", 7, 4, 0, 0, 4, 0),
                ProductRecord("SKU2", "C001", "华东区", 1200, 7, "26SS", "DR", 4, 1, 0, 0, 1, 0),
            ]
            metrics = {
                "SKU1": AllProductMetric(
                    discount=8,
                    historical_cumulative_sales=88,
                    group="成衣",
                    season="26SS",
                    inventory=12,
                    sales=5,
                ),
                "SKU2": AllProductMetric(
                    discount=7,
                    historical_cumulative_sales=55,
                    group="成衣",
                    season="26SS",
                    inventory=4,
                    sales=1,
                ),
            }
            captured = {}

            def read_sales_records_side_effect(path, include_warehouse=False):
                return current_records if Path(path) == sales_path else previous_records

            def read_other_records_side_effect(path):
                return []

            def inventory_side_effect(path, *args, **kwargs):
                return {"SKU1": 3} if Path(path) == sales_path else {"SKU1": 1, "SKU2": 2}

            def capture_outputs(output_path, reports, national_report, images, period, export_scope, **kwargs):
                captured["reports"] = reports
                captured["national"] = national_report
                return None, [], [], None, None

            with mock.patch.object(reporter, "read_sales_records", side_effect=read_sales_records_side_effect), \
                mock.patch.object(reporter, "read_other_institution_sales_records", side_effect=read_other_records_side_effect), \
                mock.patch.object(reporter, "read_all_product_metrics", return_value=metrics), \
                mock.patch.object(reporter, "read_warehouse_inventory_by_skc", side_effect=inventory_side_effect), \
                mock.patch.object(reporter, "read_other_institution_inventory_by_skc", return_value={}), \
                mock.patch.object(reporter, "extract_skc_images", return_value={}), \
                mock.patch.object(reporter, "_write_outputs_for_export_scope", side_effect=capture_outputs):
                generate_reports(
                    skc_path,
                    sales_path,
                    output_dir,
                    all_sales_file=all_path,
                    previous_sales_file=previous_sales_path,
                )

            report = captured["reports"][0]
            sku1_record = next(record for record in report.records if record.skc == "SKU1")
            self.assertEqual(report.previous_period, "0624-0710")
            self.assertEqual(report.previous_kpis["销售"], 3)
            self.assertEqual(sku1_record.previous_sales, 2)
            self.assertEqual(captured["national"].previous_period, "0624-0710")
            national_sku1 = next(
                record for record in captured["national"].all_products if record.skc == "SKU1"
            )
            self.assertEqual(national_sku1.previous_sales, 6)
            self.assertEqual(captured["national"].previous_kpis["销售"], 6)
            self.assertEqual(captured["national"].season_summary.detail_rows[0].previous_sales, 7)

    def test_generate_reports_keeps_selected_warehouse_only_skc_in_national_report(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            skc_path = tmp_path / "skc.xlsx"
            sales_path = tmp_path / "sales_0701-0731.xls"
            all_path = tmp_path / "ALL.xls"
            filter_path = tmp_path / "filter.xlsx"
            output_dir = tmp_path / "out"
            for path in (skc_path, sales_path, all_path, filter_path):
                path.write_text("placeholder")

            store_skc = "STORESKU1"
            warehouse_only_skc = "CEDCF564BIWH0C6"
            records = [
                ProductRecord(store_skc, "C001", "华东区", 1000, 8, "26SS", "DR", 2, 1, 0, 0, 1, 0),
            ]
            metrics = {
                store_skc: AllProductMetric(
                    discount=8,
                    historical_cumulative_sales=10,
                    group="成衣",
                    season="26SS",
                    inventory=2,
                    sales=1,
                    price=1000,
                    category="DR",
                ),
                warehouse_only_skc: AllProductMetric(
                    discount=0,
                    historical_cumulative_sales=0,
                    group="成衣",
                    season="26FW",
                    inventory=1,
                    sales=0,
                    price=11800,
                    category="ED",
                ),
            }
            captured = {}

            def capture_outputs(output_path, reports, national_report, images, period, export_scope, **kwargs):
                captured["reports"] = reports
                captured["national"] = national_report
                return None, [], [], None, None

            with mock.patch.object(reporter, "read_sales_records", return_value=records), \
                mock.patch.object(reporter, "read_other_institution_sales_records", return_value=[]), \
                mock.patch.object(reporter, "read_skc_filter_file", return_value={store_skc, warehouse_only_skc}), \
                mock.patch.object(reporter, "read_all_product_metrics", return_value=metrics), \
                mock.patch.object(reporter, "read_warehouse_inventory_by_skc", return_value={warehouse_only_skc: 1}), \
                mock.patch.object(reporter, "read_other_institution_inventory_by_skc", return_value={}), \
                mock.patch.object(reporter, "extract_skc_images", return_value={}), \
                mock.patch.object(reporter, "_write_outputs_for_export_scope", side_effect=capture_outputs):
                generate_reports(
                    skc_path,
                    sales_path,
                    output_dir,
                    all_sales_file=all_path,
                    skc_filter_file=filter_path,
                )

            national = captured["national"]
            self.assertEqual(national.kpis["SKC数"], 2)
            self.assertEqual([record.skc for record in national.sold_products], [store_skc])
            self.assertEqual([record.skc for record in national.unsold_products], [warehouse_only_skc])
            warehouse_only_record = national.unsold_products[0]
            self.assertEqual(warehouse_only_record.sales, 0)
            self.assertEqual(warehouse_only_record.inventory, 0)
            self.assertEqual(warehouse_only_record.warehouse_inventory, 1)
            self.assertEqual(warehouse_only_record.price, 11800)
            self.assertEqual(warehouse_only_record.category, "ED")

    def test_read_warehouse_inventory_filters_by_all_groups(self):
        class FakeSheet:
            nrows = 10

            def __init__(self):
                self.values = {
                    (7, 0): "SKU1",
                    (7, 1): "总库",
                    (7, 14): 5,
                    (8, 0): "Y12345678ZABC9",
                    (8, 1): "总库",
                    (8, 14): 7,
                    (9, 0): "SKU3",
                    (9, 1): "C001",
                    (9, 14): 11,
                }

            def cell_value(self, row, col):
                return self.values.get((row, col), "")

        class FakeWorkbook:
            def sheet_by_index(self, index):
                return FakeSheet()

        metrics = {
            "SKU1": AllProductMetric(discount=8, historical_cumulative_sales=99, group="GROUP-A"),
            "X12345678AABC0": AllProductMetric(discount=12, historical_cumulative_sales=0, group="GROUP-B"),
        }

        with mock.patch.object(reporter.xlrd, "open_workbook", return_value=FakeWorkbook()):
            total = read_warehouse_inventory("dummy.xls", metrics, {"GROUP-B"})

        self.assertEqual(total, 7)

    def test_read_warehouse_inventory_by_skc_filters_and_aggregates_style_color(self):
        class FakeSheet:
            nrows = 10

            def __init__(self):
                self.values = {
                    (7, 0): "SKU1",
                    (7, 1): "总库",
                    (7, 14): 5,
                    (8, 0): "Y12345678ZABC9",
                    (8, 1): "总库",
                    (8, 14): 7,
                    (9, 0): "X12345678AABCB1",
                    (9, 1): "总库",
                    (9, 14): 3,
                }

            def cell_value(self, row, col):
                return self.values.get((row, col), "")

        class FakeWorkbook:
            def sheet_by_index(self, index):
                return FakeSheet()

        metrics = {
            "SKU1": AllProductMetric(discount=8, historical_cumulative_sales=99, group="GROUP-A"),
            "Y12345678ZABC9": AllProductMetric(discount=12, historical_cumulative_sales=0, group="GROUP-B"),
            "X12345678AABCB1": AllProductMetric(discount=12, historical_cumulative_sales=0, group="GROUP-B"),
        }

        with mock.patch.object(reporter.xlrd, "open_workbook", return_value=FakeWorkbook()):
            exact = read_warehouse_inventory_by_skc("dummy.xls", metrics, {"GROUP-B"})
        with mock.patch.object(reporter.xlrd, "open_workbook", return_value=FakeWorkbook()):
            style_color = read_warehouse_inventory_by_skc(
                "dummy.xls",
                metrics,
                {"GROUP-B"},
                aggregation_mode=AGGREGATION_STYLE_COLOR,
            )

        self.assertEqual(exact, {"Y12345678ZABC9": 7, "X12345678AABCB1": 3})
        self.assertEqual(style_color, {"12345678ABC": 10})

    def test_read_other_institution_inventory_filters_by_all_groups(self):
        class FakeSheet:
            nrows = 11

            def __init__(self):
                self.values = {
                    (7, 0): "SKU1",
                    (7, 1): "C00A",
                    (7, 14): 5,
                    (8, 0): "Y12345678ZABC9",
                    (8, 1): "C08A",
                    (8, 14): 7,
                    (9, 0): "SKU3",
                    (9, 1): "C001",
                    (9, 14): 11,
                    (10, 0): "SKU4",
                    (10, 1): "总库",
                    (10, 14): 13,
                }

            def cell_value(self, row, col):
                return self.values.get((row, col), "")

        class FakeWorkbook:
            def sheet_by_index(self, index):
                return FakeSheet()

        metrics = {
            "SKU1": AllProductMetric(discount=8, historical_cumulative_sales=99, group="GROUP-A"),
            "X12345678AABC0": AllProductMetric(discount=12, historical_cumulative_sales=0, group="GROUP-B"),
        }

        with mock.patch.object(reporter.xlrd, "open_workbook", return_value=FakeWorkbook()):
            total = read_other_institution_inventory("dummy.xls", metrics, {"GROUP-B"})

        self.assertEqual(total, 7)

    def test_read_other_institution_inventory_by_skc_filters_and_aggregates_style_color(self):
        class FakeSheet:
            nrows = 11

            def __init__(self):
                self.values = {
                    (7, 0): "SKU1",
                    (7, 1): "C00A",
                    (7, 14): 5,
                    (8, 0): "Y12345678ZABC9",
                    (8, 1): "C08A",
                    (8, 14): 7,
                    (9, 0): "X12345678AABCB1",
                    (9, 1): "C00C",
                    (9, 14): 3,
                    (10, 0): "SKU4",
                    (10, 1): "总库",
                    (10, 14): 13,
                }

            def cell_value(self, row, col):
                return self.values.get((row, col), "")

        class FakeWorkbook:
            def sheet_by_index(self, index):
                return FakeSheet()

        metrics = {
            "SKU1": AllProductMetric(discount=8, historical_cumulative_sales=99, group="GROUP-A"),
            "Y12345678ZABC9": AllProductMetric(discount=12, historical_cumulative_sales=0, group="GROUP-B"),
            "X12345678AABCB1": AllProductMetric(discount=12, historical_cumulative_sales=0, group="GROUP-B"),
        }

        with mock.patch.object(reporter.xlrd, "open_workbook", return_value=FakeWorkbook()):
            exact = read_other_institution_inventory_by_skc("dummy.xls", metrics, {"GROUP-B"})
        with mock.patch.object(reporter.xlrd, "open_workbook", return_value=FakeWorkbook()):
            style_color = read_other_institution_inventory_by_skc(
                "dummy.xls",
                metrics,
                {"GROUP-B"},
                aggregation_mode=AGGREGATION_STYLE_COLOR,
            )

        self.assertEqual(exact, {"Y12345678ZABC9": 7, "X12345678AABCB1": 3})
        self.assertEqual(style_color, {"12345678ABC": 10})

    def test_read_other_institution_sales_records_reads_sales_without_inventory(self):
        class FakeSheet:
            nrows = 11

            def __init__(self):
                self.values = {
                    (7, 0): "SKU1",
                    (7, 1): "C00A",
                    (7, 2): "特卖内购区",
                    (7, 5): 1000,
                    (7, 6): 20,
                    (7, 12): "26SS",
                    (7, 13): "DR",
                    (7, 14): 5,
                    (7, 15): 7,
                    (7, 16): 50,
                    (7, 17): 5,
                    (7, 18): 9,
                    (7, 19): 10,
                    (8, 0): "SKU2",
                    (8, 1): "C00C",
                    (8, 15): -2,
                    (9, 0): "SKU3",
                    (9, 1): "C001",
                    (9, 15): 11,
                    (10, 0): "SKU4",
                    (10, 1): "总库",
                    (10, 15): 3,
                }

            def cell_value(self, row, col):
                return self.values.get((row, col), "")

        class FakeWorkbook:
            def sheet_by_index(self, index):
                return FakeSheet()

        with mock.patch.object(reporter.xlrd, "open_workbook", return_value=FakeWorkbook()):
            records = read_other_institution_sales_records("dummy.xls")

        self.assertEqual([record.skc for record in records], ["SKU1", "SKU2"])
        self.assertEqual([record.store for record in records], ["其他机构", "其他机构"])
        self.assertEqual(records[0].sales, 7)
        self.assertEqual(records[0].inventory, 0)
        self.assertEqual(records[0].actual_inventory, 0)
        self.assertEqual(records[0].size_inventory, ())

    def test_group_filter_selection_helper_treats_all_selected_as_no_filter(self):
        groups = ["GROUP-A", "GROUP-B", "GROUP-C"]

        self.assertEqual(_group_filter_from_selection(groups, []), [])
        self.assertIsNone(_group_filter_from_selection(groups, [0, 1, 2]))
        self.assertEqual(_group_filter_from_selection(groups, [0, 2]), ["GROUP-A", "GROUP-C"])

    def test_build_store_reports_merges_c87c_into_c878_and_excludes_special_stores(self):
        records = [
            ProductRecord("SKU1", "C878", "华中区", 1000, 20, "26SS", "DR", 2, 1, 0, 99, 1, 0, (("S", 2),)),
            ProductRecord("SKU1", "C87C", "华中区", 1000, 20, "26SS", "DR", 3, 2, 0, 99, 2, 0, (("M", 3),)),
            ProductRecord("SKU3", "C638", "西南区", 1000, 20, "26SS", "DR", 4, 1, 0, 99, 1, 0, (("36 XS", 4),)),
            ProductRecord("SKU3", "C848", "西南区", 1000, 20, "26SS", "DR", 6, 3, 0, 99, 3, 0, (("38 S", 6),)),
            ProductRecord("SKU2", "C00A", "特卖内购区", 1000, 20, "26SS", "DR", 5, 5, 0, 99, 5, 0),
        ]

        reports = build_store_reports(records, "0601-0605", top_n=20)

        self.assertEqual([report.store for report in reports], ["C878", "C638"])
        c878 = reports[0].records[0]
        self.assertEqual(c878.inventory, 5)
        self.assertEqual(c878.sales, 3)
        self.assertEqual(c878.size_inventory, (("S", 2), ("M", 3)))
        c638 = reports[1].records[0]
        self.assertEqual(c638.inventory, 10)
        self.assertEqual(c638.sales, 4)
        self.assertEqual(c638.size_inventory, (("36 XS", 4), ("38 S", 6)))

    def test_previous_sales_are_not_double_counted_for_alias_store_rows(self):
        current_records = [
            ProductRecord("SKU1", "C878", "华中区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0),
            ProductRecord("SKU1", "C87C", "华中区", 1000, 20, "26SS", "DR", 3, 2, 0, 0, 2, 0),
        ]
        previous_records = [
            ProductRecord("SKU1", "C878", "华中区", 1000, 20, "26SS", "DR", 2, 4, 0, 0, 4, 0),
            ProductRecord("SKU1", "C87C", "华中区", 1000, 20, "26SS", "DR", 3, 5, 0, 0, 5, 0),
        ]

        attached = reporter._apply_previous_sales_to_records(current_records, previous_records)
        reports = build_store_reports(attached, "0601-0605", top_n=20)

        self.assertEqual(len(reports), 1)
        self.assertEqual(reports[0].store, "C878")
        self.assertEqual(reports[0].records[0].previous_sales, 9)

    def test_extract_skc_images_maps_embedded_picture_to_skc_row(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            image_path = tmp_path / "source.png"
            Image.new("RGB", (24, 24), "#d9d9d9").save(image_path)

            workbook_path = tmp_path / "skc.xlsx"
            wb = Workbook()
            ws = wb.active
            ws["A1"] = "SKC"
            ws["B1"] = "图片"
            ws["A2"] = "SKU001"
            ws["A3"] = "SKU002"
            ws.add_image(ExcelImage(str(image_path)), "B2")
            wb.save(workbook_path)

            images = extract_skc_images(workbook_path, tmp_path / "cache")

            self.assertIn("SKU001", images)
            self.assertNotIn("SKU002", images)
            self.assertTrue(images["SKU001"].path.exists())

    def test_extract_skc_images_uses_style_color_key_for_sales_skc(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            image_path = tmp_path / "source.png"
            Image.new("RGB", (24, 24), "#d9d9d9").save(image_path)

            workbook_path = tmp_path / "skc.xlsx"
            wb = Workbook()
            ws = wb.active
            ws["A1"] = "SKC"
            ws["B1"] = "图片"
            ws["A2"] = "X12345678AABC0"
            ws.add_image(ExcelImage(str(image_path)), "B2")
            wb.save(workbook_path)

            images = extract_skc_images(
                workbook_path,
                tmp_path / "cache",
                wanted_skc={"Y12345678ZABC9"},
            )

            self.assertIn("Y12345678ZABC9", images)
            self.assertNotIn("X12345678AABC0", images)

    def test_extract_skc_images_prefers_foreground_picture_when_row_has_duplicates(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            old_picture = tmp_path / "old.png"
            foreground_picture = tmp_path / "foreground.png"
            Image.new("RGB", (80, 80), "#ff0000").save(old_picture)
            Image.new("RGB", (24, 24), "#00aa00").save(foreground_picture)

            workbook_path = tmp_path / "skc.xlsx"
            wb = Workbook()
            ws = wb.active
            ws["A1"] = "SKC"
            ws["B1"] = "图片"
            ws["A2"] = "SKU001"
            ws.add_image(ExcelImage(str(old_picture)), "B2")
            ws.add_image(ExcelImage(str(foreground_picture)), "B2")
            wb.save(workbook_path)

            images = extract_skc_images(workbook_path, tmp_path / "cache")

            with Image.open(images["SKU001"].path) as selected:
                self.assertEqual(selected.getpixel((0, 0)), (0, 170, 0))

    def test_extract_skc_images_prefers_exact_included_skc_before_style_color_fallback(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            fallback_picture = tmp_path / "fallback.png"
            exact_picture = tmp_path / "exact.png"
            Image.new("RGB", (80, 80), "#ff0000").save(fallback_picture)
            Image.new("RGB", (24, 24), "#00aa00").save(exact_picture)

            workbook_path = tmp_path / "skc.xlsx"
            wb = Workbook()
            ws = wb.active
            ws["A1"] = "SKC"
            ws["B1"] = "图片"
            ws["A2"] = "CDRCF030ACBK0B5"
            ws["A3"] = "CDRCF030AIBK0B5"
            ws.add_image(ExcelImage(str(fallback_picture)), "B2")
            ws.add_image(ExcelImage(str(exact_picture)), "B3")
            wb.save(workbook_path)

            images = extract_skc_images(
                workbook_path,
                tmp_path / "cache",
                wanted_skc={"DRCF030ABK0"},
                image_sources={"DRCF030ABK0": {"CDRCF030AIBK0B5"}},
            )

            with Image.open(images["DRCF030ABK0"].path) as selected:
                self.assertEqual(selected.getpixel((0, 0)), (0, 170, 0))

    def test_size_label_uses_excel_rows_2_and_4(self):
        label = _choose_size_label(["", "36", "365", "XS", "42", "2"])

        self.assertEqual(label, "36 XS")

    def test_kids_size_headers_use_excel_row_6_and_only_6_8_10(self):
        class FakeSheet:
            ncols = 30

            def cell_value(self, row, col):
                values = {
                    (6, 20): "库存",
                    (6, 22): "库存",
                    (6, 24): "库存",
                    (6, 26): "库存",
                    (5, 20): "6",
                    (5, 22): "7",
                    (5, 24): "8",
                    (5, 26): "10",
                }
                return values.get((row, col), "")

        self.assertEqual(_read_kids_size_headers(FakeSheet()), {20: "6", 24: "8", 26: "10"})

    def test_wrap_text_keeps_full_size_content_without_ellipsis(self):
        text = "尺码 36 XS(1), 38 S(4), 40 M(5), 42 L(1), 44 XL(1), 46 2XL(2)"

        lines = _wrap_text(text, max_chars=20)

        self.assertEqual("".join(lines).replace("，", ", "), text)
        self.assertFalse(any("..." in line or "…" in line for line in lines))

    def test_pdf_footer_text_uses_chinese_store_report_label(self):
        self.assertEqual(_pdf_footer_text("C899", "0601-0605"), "C899 商品销量报告｜0601-0605")
        self.assertEqual(
            _pdf_footer_text("C899", "0601-0605", include_internal_note=True),
            "C899 商品销量报告｜0601-0605｜仅供内部参考",
        )

    def test_pdf_product_pages_use_mobile_readable_card_density(self):
        self.assertEqual(PDF_PRODUCT_CARDS_PER_PAGE, 12)

    def test_pdf_style_uses_yahei_and_lighter_border(self):
        self.assertEqual(PDF_FONT_NAME, "MicrosoftYaHei")
        self.assertEqual(APPLE_LINE, "E8E8ED")

    def test_sales_comparison_font_color_uses_dark_red_and_green(self):
        self.assertEqual(reporter._sales_comparison_font_color(3), reporter.SALES_CHANGE_RED)
        self.assertEqual(reporter._sales_comparison_font_color("+12.5%"), reporter.SALES_CHANGE_RED)
        self.assertEqual(reporter._sales_comparison_font_color(-2), reporter.SALES_CHANGE_GREEN)
        self.assertEqual(reporter._sales_comparison_font_color("-8.0%"), reporter.SALES_CHANGE_GREEN)
        self.assertIsNone(reporter._sales_comparison_font_color(0))
        self.assertIsNone(reporter._sales_comparison_font_color(""))

    def test_pdf_table_row_allows_per_cell_sales_comparison_colors(self):
        class FakeCanvas:
            def __init__(self):
                self.current_fill = None

            def setStrokeColor(self, color):
                pass

            def setLineWidth(self, width):
                pass

            def setFillColor(self, color):
                self.current_fill = color

            def rect(self, *args, **kwargs):
                pass

        fake = FakeCanvas()
        drawn = []

        def capture_text(canvas, x, y, text, font_size, max_width, min_font_size=4.2, **kwargs):
            drawn.append((text, canvas.current_fill.hexval().replace("0x", "").upper()))

        with mock.patch.object(reporter, "_draw_pdf_text_line", side_effect=capture_text):
            reporter._draw_pdf_table_row(
                fake,
                0,
                0,
                [20, 20, 20],
                10,
                ["普通", "+3", "-2"],
                font_size=6,
                text_colors=[None, reporter.SALES_CHANGE_RED, reporter.SALES_CHANGE_GREEN],
            )

        self.assertEqual(drawn[1], ("+3", reporter.SALES_CHANGE_RED))
        self.assertEqual(drawn[2], ("-2", reporter.SALES_CHANGE_GREEN))

    def test_national_summary_logic_note_stays_on_one_line(self):
        lines = _national_summary_note_lines()

        self.assertEqual(len(lines), 1)
        self.assertIn("售罄SKC=销量>0且门店库存=0", lines[0])
        self.assertIn("已售SKC+售罄SKC+未售SKC可能小于总SKC", lines[0])

    def test_national_summary_logic_note_is_not_changed_by_card_hidden_fields(self):
        lines = _national_summary_note_lines(hidden_fields={"store_inventory"})

        self.assertEqual(len(lines), 1)
        self.assertIn("门店库存", lines[0])
        self.assertIn("售罄SKC=销量>0且门店库存=0", lines[0])

    def test_national_inventory_reconciliation_note_reports_gap(self):
        national = reporter.NationalReport(
            period="0601-0605",
            store_reports=[],
            kpis=OrderedDict([("库存", 100)]),
            all_products=[],
            sold_products=[],
            unsold_products=[],
            return_products=[],
            sold_out_products=[],
            season_summary=SeasonSummary(
                detail_rows=[],
                segment_rows=[],
                all_total=SeasonSummaryRow("全部季节总计", 0, 80, 0, 0, 0, is_total=True),
            ),
        )

        self.assertEqual(
            reporter._national_inventory_reconciliation_note(national),
            "库存核对：顶部库存 100 ｜ 季节表总计库存 80 ｜ 差异 +20（未进入季节表的库存）",
        )

    def test_hidden_field_log_text_names_white_display_behavior(self):
        self.assertEqual(_hidden_field_log_text(None), "隐藏字段：未选择")
        self.assertEqual(
            _hidden_field_log_text({"store_inventory", "total_sales"}),
            "隐藏字段白色显示：隐藏门店库存、隐藏总销售",
        )

    def test_selected_hidden_fields_reads_widget_selected_state(self):
        selected = _selected_hidden_fields_from_states(
            {
                "store_inventory": (0, True),
                "warehouse_inventory": (0, False),
                "total_sales": ("1", False),
                "historical_sales": (False, False),
            }
        )

        self.assertEqual(selected, ["store_inventory", "total_sales"])
        self.assertIn(
            "隐藏门店库存=1",
            _hidden_field_state_log_text({"store_inventory": (0, True)}),
        )

    def test_selected_hidden_fields_keeps_mirrored_gui_selection_when_widget_snapshot_misses_it(self):
        selected = _selected_hidden_fields_from_states(
            {
                "store_inventory": (0, False),
                "warehouse_inventory": (1, False),
                "total_sales": (1, False),
                "historical_sales": (1, False),
            },
            remembered_states={"store_inventory": True},
        )

        self.assertEqual(
            selected,
            ["store_inventory", "warehouse_inventory", "total_sales", "historical_sales"],
        )

    def test_product_card_detail_lines_put_season_last_and_keep_historical_sales_complete(self):
        record = ProductRecord(
            "12345678ABC",
            "C001",
            "华东区",
            1000,
            8,
            "B1, C1",
            "DR",
            12,
            3,
            0,
            0,
            3,
            0,
            (("36 XS", 2), ("38 S", 10)),
            historical_cumulative_sales=123456789,
            season_codes=("B1", "C1"),
            warehouse_inventory=8,
            other_inventory=4,
        )

        lines = _product_card_detail_lines(record, include_historical_sales=True, max_chars=16)

        self.assertNotIn("季节", lines[0])
        self.assertIn("门店库存 12", lines[0])
        self.assertIn("总库库存 8", lines[0])
        self.assertIn("其他库存 4", lines[0])
        self.assertNotIn("总库存", lines[0])
        self.assertIn("历史累计销量 123456789", "".join(lines))
        self.assertEqual(lines[-1], "季节 B1, C1")

    def test_product_card_detail_lines_keep_hidden_fields_for_white_text_rendering(self):
        record = ProductRecord(
            "12345678ABC",
            "C001",
            "华东区",
            1000,
            8,
            "B1, C1",
            "DR",
            12,
            3,
            0,
            0,
            3,
            0,
            (("36 XS", 2), ("38 S", 10)),
            historical_cumulative_sales=123456789,
            season_codes=("B1", "C1"),
            warehouse_inventory=8,
            other_inventory=4,
        )

        lines = _product_card_detail_lines(
            record,
            include_historical_sales=True,
            max_chars=16,
            hidden_fields={"store_inventory", "warehouse_inventory", "total_sales", "historical_sales"},
        )

        joined = "".join(lines)
        self.assertIn("门店库存 12", joined)
        self.assertIn("总库库存 8", joined)
        self.assertIn("其他库存 4", joined)
        self.assertIn("总销售 3", joined)
        self.assertIn("历史累计销量 123456789", joined)
        self.assertEqual(lines[-1], "季节 B1, C1")

    def test_product_card_detail_line_runs_mark_hidden_fields_for_white_rendering(self):
        record = ProductRecord(
            "12345678ABC",
            "C001",
            "华东区",
            1000,
            8,
            "B1, C1",
            "DR",
            12,
            3,
            0,
            0,
            3,
            0,
            (("36 XS", 2), ("38 S", 10)),
            historical_cumulative_sales=123456789,
            season_codes=("B1", "C1"),
            warehouse_inventory=8,
            other_inventory=4,
        )

        runs = reporter._product_card_detail_line_runs(
            record,
            include_historical_sales=True,
            max_chars=60,
            hidden_fields={"store_inventory", "warehouse_inventory", "total_sales", "historical_sales"},
        )
        first_line = [(run.text, run.hidden) for run in runs[0]]

        self.assertIn(("门店库存 12", True), first_line)
        self.assertIn(("总库库存 8", True), first_line)
        self.assertIn(("其他库存 4", True), first_line)
        self.assertIn(("总销售 3", True), first_line)
        self.assertTrue(
            any(
                run.hidden and "历史累计销量" in run.text
                for line in runs
                for run in line
            )
        )

    def test_product_card_detail_lines_include_previous_sales_comparison_when_available(self):
        record = ProductRecord(
            "12345678ABC",
            "C001",
            "华东区",
            1000,
            8,
            "B1, C1",
            "DR",
            12,
            5,
            0,
            0,
            3,
            0,
            (("36 XS", 2), ("38 S", 10)),
            previous_sales=2,
        )

        lines = _product_card_detail_lines(
            record,
            include_historical_sales=False,
            include_previous_sales_comparison=True,
            max_chars=32,
        )

        joined = "".join(lines)
        self.assertIn("上周期销售 2", joined)
        self.assertIn("销售变化 +3", joined)

    def test_draw_pdf_text_runs_uses_white_for_hidden_runs(self):
        class FakeCanvas:
            def __init__(self):
                self.current_color = None
                self.drawn = []

            def stringWidth(self, text, font_name, font_size):
                return len(text) * font_size * 0.5

            def setFillColor(self, color):
                self.current_color = color

        fake = FakeCanvas()

        def capture_draw(canvas, x, y, text, font_size, char_space=0.0, fill_color=None):
            canvas.drawn.append((text, canvas.current_color, fill_color))

        with mock.patch.object(reporter, "_draw_latin_text", side_effect=capture_draw):
            reporter._draw_pdf_text_runs(
                fake,
                0,
                0,
                [
                    reporter.ProductCardTextRun("隐藏字段", hidden=True),
                    reporter.ProductCardTextRun("显示字段", hidden=False),
                ],
                font_size=8,
                max_width=200,
            )

        self.assertEqual(fake.drawn[0], ("隐藏字段", reporter.colors.white, reporter.colors.white))
        self.assertEqual(
            fake.drawn[1],
            (
                "显示字段",
                reporter.colors.HexColor(f"#{reporter.APPLE_MUTED}"),
                reporter.colors.HexColor(f"#{reporter.APPLE_MUTED}"),
            ),
        )

    def test_draw_pdf_text_runs_writes_color_inside_text_object(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "white_text.pdf"
            pdf = canvas.Canvas(str(path), pagesize=A4)
            reporter._register_pdf_fonts()
            reporter._draw_pdf_text_runs(
                pdf,
                50,
                800,
                [
                    reporter.ProductCardTextRun("HIDDEN", hidden=True),
                    reporter.ProductCardTextRun("VISIBLE", hidden=False),
                ],
                font_size=10,
                max_width=300,
            )
            pdf.save()

            from pypdf import PdfReader

            stream = PdfReader(str(path)).pages[0].get_contents().get_data().decode(
                "latin1",
                errors="replace",
            )
            hidden_block_start = stream.rfind("BT", 0, stream.find("(HIDDEN)"))
            hidden_block = stream[hidden_block_start : stream.find("(HIDDEN)") + len("(HIDDEN)")]
            self.assertIn("1 1 1 rg", hidden_block)

    def test_product_card_detail_lines_keep_size_line_compact_when_possible(self):
        record = ProductRecord(
            "SKU1",
            "C001",
            "华东区",
            1000,
            8,
            "26SS",
            "DR",
            12,
            3,
            0,
            0,
            3,
            0,
            (("6", 1), ("8", 1), ("10", 1)),
        )

        lines = _product_card_detail_lines(record, include_historical_sales=False, max_chars=12)

        self.assertIn("尺码 6(1), 8(1), 10(1)", lines)

    def test_discount_display_uses_integer_text_without_decimal_places(self):
        zero_discount = ProductRecord(
            "SKU0",
            "C001",
            "华东区",
            1000,
            0.0,
            "26SS",
            "DR",
            1,
            1,
            0,
            0,
            1,
            0,
        )
        rounded_discount = replace(zero_discount, discount=8.6)

        self.assertEqual(_display_discount(zero_discount), "0")
        self.assertEqual(_display_discount(rounded_discount), "9")
        self.assertEqual(_format_season_discount_percent(0), "100%")

    def test_product_card_layout_has_equal_text_margins_and_larger_image_area(self):
        layout = _product_card_layout(10, 20, 174, 170)

        self.assertEqual(layout["text_x"] - 10, 10 + 174 - layout["text_right"])
        self.assertEqual(layout["image_x"] - 10, 10 + 174 - layout["image_right"])
        self.assertGreater(layout["image_height"], 62)

    def test_excel_report_writes_logic_notes_and_blank_missing_image_cell(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_path = Path(tmp) / "report.xlsx"
            records = [
                ProductRecord(
                    "SKU1",
                    "C001",
                    "华东区",
                    1000,
                    20,
                    "26SS",
                    "DR",
                    2,
                    1,
                    0,
                    0,
                    1,
                    0,
                    (("36 XS", 2),),
                )
            ]
            report = build_store_report("C001", records, "0601-0605", top_n=20)

            _write_excel_report(output_path, [report], {}, "0601-0605")

            wb = openpyxl.load_workbook(output_path, data_only=True)
            ws = wb["C001"]
            self.assertEqual(ws["A9"].value, "计算逻辑：总SKC=本周期全部SKC；已售SKC/未售SKC按款号+颜色唯一值；退货SKC销量<0，因此已售SKC+未售SKC可能小于总SKC。")
            self.assertEqual(ws["A10"].value, reporter.AVERAGE_DISCOUNT_NOTE)
            self.assertEqual(ws["C8"].value, "20")
            self.assertIn("计算逻辑", ws["A12"].value)
            self.assertEqual(ws["D14"].value, 20)
            self.assertIsNone(ws["A14"].value)
            wb.close()

    def test_excel_report_uses_style_color_discount_label_and_season_codes(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_path = Path(tmp) / "report.xlsx"
            records = [
                ProductRecord("X12345678AABCB1", "C001", "华东区", 1000, 8, "26SS", "DR", 2, 1, 0, 0, 1, 0),
                ProductRecord("X12345678AABCC1", "C001", "华东区", 1000, 7, "26SS", "DR", 4, 2, 0, 0, 2, 0),
            ]
            aggregated = aggregate_records_by_style_color(records)
            report = build_store_report("C001", aggregated, "0601-0605", top_n=20)

            _write_excel_report(output_path, [report], {}, "0601-0605")

            wb = openpyxl.load_workbook(output_path, data_only=True)
            ws = wb["C001"]
            self.assertEqual(ws["B14"].value, "12345678ABC")
            self.assertEqual(ws["D14"].value, "8, 7")
            self.assertEqual(ws["I14"].value, "B1, C1")
            wb.close()

    def test_excel_report_formats_numeric_discount_as_integer(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_path = Path(tmp) / "report.xlsx"
            report = build_store_report(
                "C001",
                [
                    ProductRecord(
                        "SKU1",
                        "C001",
                        "华东区",
                        1000,
                        0.0,
                        "26SS",
                        "DR",
                        2,
                        1,
                        0,
                        0,
                        1,
                        0,
                    )
                ],
                "0601-0605",
            )

            _write_excel_report(output_path, [report], {}, "0601-0605")

            wb = openpyxl.load_workbook(output_path, data_only=True)
            ws = wb["C001"]
            self.assertEqual(ws["D14"].value, 0)
            self.assertEqual(ws["D14"].number_format, "0")
            wb.close()

    def test_region_outputs_are_written_under_region_named_folders(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_dir = Path(tmp)
            east_report = build_store_report(
                "C001",
                [ProductRecord("SKU1", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0)],
                "0601-0605",
            )
            north_report = build_store_report(
                "C002",
                [ProductRecord("SKU2", "C002", "华北区", 1000, 20, "26SS", "DR", 3, 0, 0, 0, 0, 0)],
                "0601-0605",
            )

            workbooks, pdfs = _write_region_outputs(
                output_dir,
                [east_report, north_report],
                {},
                "0601-0605",
            )

            self.assertTrue((output_dir / "华东区").is_dir())
            self.assertTrue((output_dir / "华北区").is_dir())
            self.assertEqual(len(workbooks), 2)
            self.assertEqual(len(pdfs), 2)
            self.assertTrue((output_dir / "华东区" / "product_sales_report_华东区_0601-0605.xlsx").exists())
            self.assertTrue((output_dir / "华东区" / "C001_0601-0605.pdf").exists())

    def test_export_scope_national_writes_only_national_outputs(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_dir = Path(tmp)
            report = build_store_report(
                "C001",
                [ProductRecord("SKU1", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0)],
                "0601-0605",
            )
            national = build_national_report([report], "0601-0605")

            result = _write_outputs_for_export_scope(
                output_dir,
                [report],
                national,
                {},
                "0601-0605",
                EXPORT_SCOPE_NATIONAL,
            )

            workbook_path, region_workbooks, pdfs, national_workbook, national_pdf = result
            self.assertIsNone(workbook_path)
            self.assertEqual(region_workbooks, [])
            self.assertEqual(pdfs, [])
            self.assertTrue(national_workbook.exists())
            self.assertTrue(national_pdf.exists())
            self.assertFalse((output_dir / "华东区").exists())

    def test_export_scope_region_writes_region_workbooks_without_store_pdfs(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_dir = Path(tmp)
            report = build_store_report(
                "C001",
                [ProductRecord("SKU1", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0)],
                "0601-0605",
            )
            national = build_national_report([report], "0601-0605")

            result = _write_outputs_for_export_scope(
                output_dir,
                [report],
                national,
                {},
                "0601-0605",
                EXPORT_SCOPE_REGION,
            )

            workbook_path, region_workbooks, pdfs, national_workbook, national_pdf = result
            self.assertIsNone(workbook_path)
            self.assertEqual(len(region_workbooks), 1)
            self.assertEqual(pdfs, [])
            self.assertIsNone(national_workbook)
            self.assertIsNone(national_pdf)
            self.assertTrue((output_dir / "华东区" / "product_sales_report_华东区_0601-0605.xlsx").exists())
            self.assertFalse((output_dir / "华东区" / "C001_0601-0605.pdf").exists())

    def test_export_scope_store_writes_region_workbooks_and_store_pdfs(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_dir = Path(tmp)
            report = build_store_report(
                "C001",
                [ProductRecord("SKU1", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0)],
                "0601-0605",
            )
            national = build_national_report([report], "0601-0605")

            result = _write_outputs_for_export_scope(
                output_dir,
                [report],
                national,
                {},
                "0601-0605",
                EXPORT_SCOPE_STORE,
            )

            workbook_path, region_workbooks, pdfs, national_workbook, national_pdf = result
            self.assertIsNone(workbook_path)
            self.assertEqual(len(region_workbooks), 1)
            self.assertEqual(len(pdfs), 1)
            self.assertIsNone(national_workbook)
            self.assertIsNone(national_pdf)
            self.assertTrue((output_dir / "华东区" / "product_sales_report_华东区_0601-0605.xlsx").exists())
            self.assertTrue((output_dir / "华东区" / "C001_0601-0605.pdf").exists())

    def test_national_report_aggregates_skus_and_sorts_lists(self):
        reports = [
            build_store_report(
                "C001",
                [
                    ProductRecord("SKU1", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0, (("36 XS", 2),)),
                    ProductRecord("SKU2", "C001", "华东区", 1000, 20, "26SS", "DR", 8, 0, 0, 0, 0, 0, (("38 S", 8),)),
                    ProductRecord("SKU3", "C001", "华东区", 1000, 20, "26SS", "DR", 0, 2, 0, 0, 2, 0),
                ],
                "0601-0605",
            ),
            build_store_report(
                "C002",
                [
                    ProductRecord("SKU1", "C002", "华北区", 1000, 20, "26SS", "DR", 3, 4, 0, 0, 4, 0, (("40 M", 3),)),
                    ProductRecord("SKU4", "C002", "华北区", 1000, 20, "26SS", "DR", 10, 0, 0, 0, 0, 0),
                ],
                "0601-0605",
            ),
        ]

        national = build_national_report(
            reports,
            "0601-0605",
            historical_sales={"SKU1": 99, "SKU2": 12},
            warehouse_inventory=100,
            warehouse_inventory_by_skc={"SKU1": 6, "SKU2": 4},
            other_institution_inventory=22,
            other_inventory_by_skc={"SKU1": 11, "SKU4": 2},
            other_institution_codes=("C00A", "C00B", "C00C", "C0T4", "C08A"),
        )

        self.assertEqual(national.store_count, 2)
        self.assertEqual(national.kpis["已售SKC"], 1)
        self.assertEqual(national.kpis["未售SKC"], 2)
        self.assertEqual(national.kpis["库存"], 145)
        self.assertEqual(national.store_inventory, 23)
        self.assertEqual(national.warehouse_inventory, 100)
        self.assertEqual(national.other_institution_inventory, 22)
        self.assertEqual(national.other_institution_codes, ("C00A", "C00B", "C00C", "C0T4", "C08A"))
        self.assertNotIn("无销售无库存SKC", national.kpis)
        self.assertNotIn("有销售SKC数", national.kpis)
        self.assertNotIn("无销售SKC数", national.kpis)
        self.assertEqual([item.skc for item in national.sold_products], ["SKU1"])
        self.assertEqual(national.sold_products[0].sales, 5)
        self.assertEqual(national.sold_products[0].inventory, 5)
        self.assertEqual(national.sold_products[0].warehouse_inventory, 6)
        self.assertEqual(national.sold_products[0].other_inventory, 11)
        self.assertEqual(national.sold_products[0].historical_cumulative_sales, 99)
        self.assertEqual(national.sold_products[0].size_inventory, (("36 XS", 2), ("40 M", 3)))
        self.assertEqual([item.skc for item in national.unsold_products], ["SKU4", "SKU2"])
        self.assertEqual(national.unsold_products[1].historical_cumulative_sales, 12)
        self.assertEqual([item.skc for item in national.sold_out_products], ["SKU3"])
        self.assertFalse(
            {item.skc for item in national.sold_products}
            & {item.skc for item in national.sold_out_products}
        )

    def test_national_report_counts_sold_and_unsold_by_style_color(self):
        reports = [
            build_store_report(
                "C001",
                [
                    ProductRecord("A12345678XABC01", "C001", "华东区", 100, 10, "26SS", "DR", 2, 3, 0, 0, 3, 0),
                    ProductRecord("B12345678YABC02", "C001", "华东区", 100, 10, "26SS", "DR", 4, 5, 0, 0, 5, 0),
                    ProductRecord("C12345678ZABC03", "C001", "华东区", 100, 10, "26SS", "DR", 6, 0, 0, 0, 0, 0),
                    ProductRecord("D12345678WABC04", "C001", "华东区", 100, 10, "26SS", "DR", 8, 0, 0, 0, 0, 0),
                ],
                "0601-0605",
            )
        ]

        national = build_national_report(reports, "0601-0605")

        self.assertEqual(national.kpis["SKC数"], 4)
        self.assertEqual(national.kpis["已售SKC"], 1)
        self.assertEqual(national.kpis["未售SKC"], 1)
        self.assertEqual(
            {item.skc for item in national.sold_products},
            {"A12345678XABC01", "B12345678YABC02"},
        )
        self.assertEqual(
            {item.skc for item in national.unsold_products},
            {"C12345678ZABC03", "D12345678WABC04"},
        )

    def test_national_inventory_detail_separates_fragrance_warehouse(self):
        report = build_store_report(
            "C001",
            [
                ProductRecord(
                    "SKU1",
                    "C001",
                    "华东区",
                    1000,
                    20,
                    "26SS",
                    "DR",
                    23,
                    1,
                    0,
                    0,
                    1,
                    0,
                )
            ],
            "0601-0605",
        )
        national = build_national_report(
            [report],
            "0601-0605",
            warehouse_inventory=100,
            other_institution_inventory=22,
            fragrance_warehouse_inventory=4,
        )

        self.assertEqual(national.kpis["库存"], 145)
        self.assertEqual(
            reporter._national_inventory_detail_line(national),
            "总库 100｜香水仓 4｜*其他机构 22｜门店 19",
        )

    def test_national_report_all_products_only_uses_store_sales_categories(self):
        reports = [
            build_store_report(
                "C001",
                [
                    ProductRecord("SOLD", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0),
                    ProductRecord("RETURN", "C001", "华东区", 1000, 20, "26SS", "DR", 6, -1, 0, 0, 2, 0),
                ],
                "0601-0605",
            )
        ]

        national = build_national_report(
            reports,
            "0601-0605",
            all_product_metrics={
                "ALLONLY": AllProductMetric(
                    discount=8,
                    historical_cumulative_sales=10,
                    group="G",
                    season="26SS",
                    inventory=4,
                    sales=0,
                    price=888,
                    category="TP",
                ),
            },
        )

        self.assertEqual([item.skc for item in national.sold_products], ["SOLD"])
        self.assertEqual(national.unsold_products, [])
        self.assertEqual([item.skc for item in national.all_products], ["SOLD", "RETURN"])
        self.assertNotIn("ALLONLY", [item.skc for item in national.all_products])
        returned = next(item for item in national.all_products if item.skc == "RETURN")
        self.assertEqual(returned.sales, -1)

    def test_national_report_counts_returns_as_gap_between_total_and_sold_unsold(self):
        reports = [
            build_store_report(
                "C001",
                [
                    ProductRecord("SOLD", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0),
                    ProductRecord("UNSOLD", "C001", "华东区", 1000, 20, "26SS", "DR", 0, 0, 0, 0, 0, 0),
                    ProductRecord("RETURN", "C001", "华东区", 1000, 20, "26SS", "DR", 1, -1, 0, 0, 0, 0),
                ],
                "0601-0605",
            )
        ]

        national = build_national_report(reports, "0601-0605")

        self.assertEqual(national.kpis["SKC数"], 3)
        self.assertEqual(national.kpis["已售SKC"], 1)
        self.assertEqual(national.kpis["未售SKC"], 1)
        self.assertEqual([record.skc for record in national.return_products], ["RETURN"])
        self.assertNotIn("无销售无库存SKC", national.kpis)

    def test_national_excel_writes_logic_note_and_historical_sales_column(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_path = Path(tmp) / "national.xlsx"
            reports = [
                build_store_report(
                    "C001",
                    [
                        ProductRecord("SKU1", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 1, 0, 0, 1, 0),
                        ProductRecord("SKU2", "C001", "华东区", 1000, 20, "26SS", "DR", 0, 0, 0, 0, 0, 0),
                        ProductRecord("SKU3", "C001", "华东区", 1000, 20, "26SS", "DR", 0, 2, 0, 0, 2, 0),
                    ],
                    "0601-0605",
                )
            ]
            national = build_national_report(
                reports,
                "0601-0605",
                historical_sales={"SKU1": 88},
                warehouse_inventory=10,
                other_institution_inventory=3,
                other_institution_codes=("C00A", "C00B"),
            )
            national = replace(
                national,
                return_products=[
                    ProductRecord("RETURN", "全国", "全国", 1000, 20, "26SS", "DR", 1, -1, 0, 0, 0, 0)
                ],
            )

            _write_national_excel_report(output_path, national, {})

            wb = openpyxl.load_workbook(output_path, data_only=True)
            overview = wb["全国总览"]
            self.assertIn(
                "计算逻辑：总SKC=本周期出现的全部SKC；已售SKC=销量>0且门店库存>0的款号+颜色唯一值；售罄SKC=销量>0且门店库存=0的款号+颜色唯一值；未售SKC=销量=0的款号+颜色唯一值；发生退货SKC在此区间销量<0，因此已售SKC+售罄SKC+未售SKC可能小于总SKC。",
                overview["A3"].value,
            )
            self.assertIn("库存核对：顶部库存 15 ｜ 季节表总计库存 2 ｜ 差异 +13（未进入季节表的库存）", overview["A3"].value)
            self.assertEqual(overview["I12"].value, "已售SKC")
            self.assertEqual(overview["J12"].value, "未售SKC")
            self.assertNotIn("无销售无库存SKC", [overview.cell(row, col).value for row in (4, 7) for col in (1, 3, 5, 7, 9)])
            inventory_value = next(
                overview.cell(row + 1, col).value
                for row in (4, 7)
                for col in (1, 3, 5, 7, 9)
                if overview.cell(row, col).value == "库存"
            )
            self.assertIn("总库 10｜*其他机构 3｜门店 2", inventory_value)
            self.assertNotIn("\n门店库存", inventory_value)
            self.assertEqual(
                overview["A15"].value,
                "*其他机构包含的机构编码：C00A、C00B",
            )
            self.assertEqual(
                _national_other_institution_note(national),
                "*其他机构包含的机构编码：C00A、C00B",
            )
            hidden_inventory_value = _format_national_metric_value(
                national,
                "库存",
                national.kpis["库存"],
                hidden_fields={"warehouse_inventory", "store_inventory"},
            )
            self.assertIn("*其他机构 3", hidden_inventory_value)
            self.assertNotIn("总库", hidden_inventory_value)
            self.assertNotIn("门店", hidden_inventory_value)

            self.assertEqual(wb.sheetnames, ["全国总览", "销售>0", "销售=0或<0", "售罄SKC"])
            sold = wb["销售>0"]
            self.assertEqual(sold["A1"].value, "销售>0 商品SKC清单")
            self.assertEqual(sold["G2"].value, "历史累计销量")
            self.assertNotIn(
                "SKU3",
                [sold.cell(row, 2).value for row in range(3, sold.max_row + 1)],
            )
            sku1_row = next(
                row
                for row in range(3, sold.max_row + 1)
                if sold.cell(row, 2).value == "SKU1"
            )
            self.assertEqual(sold.cell(sku1_row, 7).value, 88)
            zero_or_negative = wb["销售=0或<0"]
            self.assertEqual(zero_or_negative["A1"].value, "销售=0 或 销售<0 商品SKC清单")
            self.assertEqual(
                [zero_or_negative.cell(row, 2).value for row in range(3, zero_or_negative.max_row + 1)],
                ["SKU2", "RETURN"],
            )
            self.assertEqual(zero_or_negative["F4"].value, -1)
            sold_out = wb["售罄SKC"]
            self.assertEqual(sold_out["A1"].value, "售罄SKC 商品清单")
            self.assertEqual(sold_out["B3"].value, "SKU3")
            wb.close()

    def test_national_pdf_combines_zero_and_negative_sales_products(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_path = Path(tmp) / "national_combined.pdf"
            records = [
                ProductRecord("ZERO", "C001", "华东区", 1000, 20, "26SS", "DR", 2, 0, 0, 0, 0, 0),
                ProductRecord("RETURN", "C001", "华东区", 1000, 20, "26SS", "DR", 2, -1, 0, 0, 0, 0),
            ]
            report = build_store_report("C001", records, "0601-0605")
            national = build_national_report([report], "0601-0605")

            _write_national_pdf_report(output_path, national, {})

            from pypdf import PdfReader

            text = "\n".join(page.extract_text() or "" for page in PdfReader(str(output_path)).pages)
            self.assertIn("销售=0 或 销售<0 商品SKC清单", text)
            self.assertIn("ZERO", text)
            self.assertIn("RETURN", text)
            self.assertNotIn("全国 | 销售=0 商品SKC清单", text)
            self.assertNotIn("全国 | 销售<0 商品SKC清单", text)

    def test_write_product_section_whitens_selected_columns_without_removing_them(self):
        wb = Workbook()
        ws = wb.active
        _write_product_section(
            ws,
            1,
            "销售>0 商品清单",
            [
                ProductRecord(
                    "SKU1",
                    "C001",
                    "华东区",
                    1000,
                    8,
                    "26SS",
                    "DR",
                    12,
                    3,
                    20,
                    0,
                    5,
                    0,
                    (("36 XS", 12),),
                    historical_cumulative_sales=88,
                    season_codes=("B1",),
                    warehouse_inventory=6,
                )
            ],
            {},
            include_historical_sales=True,
            hidden_fields={"store_inventory", "total_sales", "historical_sales"},
        )

        self.assertEqual(
            [ws.cell(2, col).value for col in range(1, 12)],
            [
                "图片",
                "SKC",
                "价格",
                "折扣",
                "门店库存",
                "总销售",
                "历史累计销量",
                "售罄率",
                "库存尺码",
                "季号",
                "类别",
            ],
        )
        self.assertEqual(ws.cell(3, 2).value, "SKU1")
        self.assertEqual(ws.cell(3, 5).value, 12)
        self.assertEqual(ws.cell(3, 6).value, 3)
        self.assertEqual(ws.cell(3, 7).value, 88)
        self.assertEqual(ws.cell(3, 8).value, 20)
        font_rgb = lambda cell: (
            cell.font.color.rgb[-6:]
            if cell.font.color is not None and cell.font.color.type == "rgb"
            else ""
        )
        self.assertEqual(font_rgb(ws.cell(2, 5)), "FFFFFF")
        self.assertEqual(font_rgb(ws.cell(3, 5)), "FFFFFF")
        self.assertEqual(font_rgb(ws.cell(3, 6)), "FFFFFF")
        self.assertEqual(font_rgb(ws.cell(3, 7)), "FFFFFF")
        self.assertNotEqual(font_rgb(ws.cell(3, 8)), "FFFFFF")

    def test_write_product_section_adds_previous_sales_columns_when_comparison_present(self):
        wb = Workbook()
        ws = wb.active
        _write_product_section(
            ws,
            1,
            "销售>0 商品清单",
            [
                ProductRecord(
                    "SKU1",
                    "C001",
                    "华东区",
                    1000,
                    8,
                    "26SS",
                    "DR",
                    12,
                    5,
                    20,
                    0,
                    5,
                    0,
                    (("36 XS", 12),),
                    previous_sales=2,
                )
            ],
            {},
            include_previous_sales=True,
        )

        self.assertEqual(
            [ws.cell(2, col).value for col in range(1, 12)],
            [
                "图片",
                "SKC",
                "价格",
                "折扣",
                "门店库存",
                "总销售",
                "上周期销售",
                "销售变化",
                "售罄率",
                "库存尺码",
                "季号",
            ],
        )
        self.assertEqual(ws.cell(3, 7).value, 2)
        self.assertEqual(ws.cell(3, 8).value, 3)

    def test_national_pdf_writes_sold_out_product_cards(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_path = Path(tmp) / "national.pdf"
            report = build_store_report(
                "C001",
                [
                    ProductRecord("SKU1", "C001", "华东区", 1000, 0.0, "26SS", "DR", 0, 2, 0, 0, 2, 0),
                ],
                "0601-0605",
            )
            national = build_national_report([report], "0601-0605")

            _write_national_pdf_report(output_path, national, {})

            from pypdf import PdfReader

            text = "\n".join(page.extract_text() or "" for page in PdfReader(str(output_path)).pages)
            self.assertIn("售罄SKC 商品清单", text)
            self.assertIn("SKU1", text)
            self.assertIn("折扣 0", text)
            self.assertNotIn("折扣 0.0", text)

    def test_national_pdf_hides_selected_product_card_fields(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_path = Path(tmp) / "national_hidden.pdf"
            record = ProductRecord(
                "SKU1",
                "C001",
                "华东区",
                1000,
                8,
                "26SS",
                "DR",
                12,
                3,
                0,
                0,
                3,
                0,
            )
            report = build_store_report("C001", [record], "0601-0605")
            season_summary = SeasonSummary(
                detail_rows=[
                    SeasonSummaryRow(
                        "26SS",
                        1,
                        12,
                        3,
                        8,
                        20,
                        historical_cumulative_sales=123,
                        historical_sell_through=90,
                    )
                ],
                segment_rows=[],
                all_total=SeasonSummaryRow(
                    "全部季节总计",
                    1,
                    12,
                    3,
                    8,
                    20,
                    historical_cumulative_sales=123,
                    historical_sell_through=90,
                    is_total=True,
                ),
            )
            national = build_national_report(
                [report],
                "0601-0605",
                historical_sales={"SKU1": 123},
                warehouse_inventory=10,
                warehouse_inventory_by_skc={"SKU1": 10},
                season_summary=season_summary,
            )

            _write_national_pdf_report(
                output_path,
                national,
                {},
                hidden_fields={
                    "store_inventory",
                    "warehouse_inventory",
                    "total_sales",
                    "historical_sales",
                },
            )

            from pypdf import PdfReader

            reader = PdfReader(str(output_path))
            summary_text = reader.pages[0].extract_text() or ""
            product_text = "\n".join(page.extract_text() or "" for page in reader.pages[1:])
            self.assertIn("售罄SKC=销量>0且门店库存=0", summary_text)
            self.assertIn("历史累计销量", summary_text)
            self.assertIn("历史累计售罄率", summary_text)
            self.assertIn(
                "库存核对：顶部库存 22 ｜ 季节表总计库存 12 ｜ 差异 +10（未进入季节表的库存）",
                summary_text,
            )
            self.assertIn("总库库存", product_text)
            self.assertIn("总销售", product_text)
            self.assertIn("历史累计销量", product_text)
            self.assertIn("门店库存", product_text)

    def test_national_summary_layout_keeps_text_clear_with_previous_period(self):
        layout = reporter._national_summary_layout(A4[0], A4[1], has_previous_period=True)

        self.assertLessEqual(layout["kpi_top"], layout["subtitle_y"] - 10)
        self.assertGreaterEqual(layout["kpi_bottom"] - layout["note_y"], 12)
        self.assertGreaterEqual(layout["store_title_gap"], 8)

    def test_national_excel_keeps_product_columns_when_card_fields_are_hidden(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_path = Path(tmp) / "national_hidden.xlsx"
            record = ProductRecord(
                "SKU1",
                "C001",
                "华东区",
                1000,
                8,
                "26SS",
                "DR",
                12,
                3,
                0,
                0,
                3,
                0,
                historical_cumulative_sales=123,
                warehouse_inventory=10,
            )
            report = build_store_report("C001", [record], "0601-0605")
            national = build_national_report(
                [report],
                "0601-0605",
                historical_sales={"SKU1": 123},
                warehouse_inventory=10,
                warehouse_inventory_by_skc={"SKU1": 10},
            )

            _write_national_excel_report(
                output_path,
                national,
                {},
                hidden_fields={"store_inventory", "warehouse_inventory", "total_sales", "historical_sales"},
            )

            workbook = openpyxl.load_workbook(output_path, data_only=True)
            overview = workbook["全国总览"]
            sold = workbook["销售>0"]
            self.assertIn(
                "计算逻辑：总SKC=本周期出现的全部SKC；已售SKC=销量>0且门店库存>0的款号+颜色唯一值；售罄SKC=销量>0且门店库存=0的款号+颜色唯一值；未售SKC=销量=0的款号+颜色唯一值；发生退货SKC在此区间销量<0，因此已售SKC+售罄SKC+未售SKC可能小于总SKC。",
                overview["A3"].value,
            )
            self.assertIn("库存核对：顶部库存 22 ｜ 季节表总计库存 12 ｜ 差异 +10（未进入季节表的库存）", overview["A3"].value)
            self.assertEqual(
                [sold.cell(2, col).value for col in range(1, 11)],
                ["图片", "SKC", "价格", "折扣", "门店库存", "总销售", "历史累计销量", "售罄率", "库存尺码", "季号"],
            )
            workbook.close()

    def test_season_summary_excel_table_writes_detail_segments_and_all_total(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_path = Path(tmp) / "season.xlsx"
            wb = Workbook()
            ws = wb.active
            summary = build_season_summary(
                [
                    ProductRecord("A", "C001", "华东区", 1000, 8, "23SS", "DR", 2, 1, 0, 0, 1, 0, metric_season="23SS"),
                    ProductRecord("B", "C001", "华东区", 1000, 6, "24FW", "DR", 3, 2, 0, 0, 2, 0, metric_season="24FW"),
                    ProductRecord("C", "C001", "华东区", 1000, 5, "25SS", "DR", 5, 0, 0, 0, 0, 0, metric_season="25SS"),
                ],
                season_from="23SS",
                season_to="24FW",
            )

            _write_season_summary_excel_table(ws, summary, start_row=1, start_col=12)
            wb.save(output_path)
            wb.close()

            loaded = openpyxl.load_workbook(output_path, data_only=True)
            ws = loaded.active
            self.assertEqual(ws["L1"].value, "库存销量按季节分布")
            self.assertEqual(ws["L3"].value, "23SS")
            self.assertEqual(ws["L4"].value, "24FW")
            self.assertEqual(ws["L5"].value, "23汇总")
            self.assertEqual(ws["M5"].value, 1)
            self.assertEqual(ws["L6"].value, "24汇总")
            self.assertEqual(ws["M6"].value, 1)
            self.assertEqual(ws["L7"].value, "全部季节总计")
            self.assertEqual(ws["M7"].value, 3)
            loaded.close()

    def test_season_summary_excel_table_colors_sales_change_columns(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_path = Path(tmp) / "season_change_colors.xlsx"
            wb = Workbook()
            ws = wb.active
            summary = SeasonSummary(
                detail_rows=[
                    SeasonSummaryRow("26SS", 1, 10, 12, 8, 0, previous_sales=5),
                    SeasonSummaryRow("26FW", 1, 10, 3, 8, 0, previous_sales=6),
                ],
                segment_rows=[],
                all_total=SeasonSummaryRow("全部季节总计", 2, 20, 15, 8, 0, previous_sales=11, is_total=True),
            )

            _write_season_summary_excel_table(
                ws,
                summary,
                start_row=1,
                start_col=1,
                include_previous_sales_comparison=True,
            )
            wb.save(output_path)
            wb.close()

            loaded = openpyxl.load_workbook(output_path, data_only=True)
            ws = loaded.active
            self.assertEqual(ws["F2"].value, "销售变化")
            self.assertEqual(ws["G2"].value, "变化率")
            self.assertEqual(self._cell_font_rgb(ws["F3"]), reporter.SALES_CHANGE_RED)
            self.assertEqual(self._cell_font_rgb(ws["G3"]), reporter.SALES_CHANGE_RED)
            self.assertEqual(self._cell_font_rgb(ws["F4"]), reporter.SALES_CHANGE_GREEN)
            self.assertEqual(self._cell_font_rgb(ws["G4"]), reporter.SALES_CHANGE_GREEN)
            loaded.close()

    def test_season_summary_excel_table_inserts_range_totals_after_range_end(self):
        with tempfile.TemporaryDirectory() as tmp:
            output_path = Path(tmp) / "season_ranges.xlsx"
            wb = Workbook()
            ws = wb.active
            summary = build_season_summary(
                [
                    ProductRecord("A", "C001", "华东区", 1000, 8, "23SS", "DR", 2, 1, 0, 0, 1, 0, historical_cumulative_sales=10, metric_season="23SS"),
                    ProductRecord("B", "C001", "华东区", 1000, 6, "24FW", "DR", 3, 2, 0, 0, 2, 0, historical_cumulative_sales=20, metric_season="24FW"),
                    ProductRecord("C", "C001", "华东区", 1000, 5, "26SS", "DR", 5, 3, 0, 0, 3, 0, historical_cumulative_sales=30, metric_season="26SS"),
                ],
                season_ranges=[
                    ("23SS-24FW汇总", "23SS", "24FW"),
                    ("25SS-26FW汇总", "25SS", "26FW"),
                ],
            )

            _write_season_summary_excel_table(ws, summary, start_row=1, start_col=12)
            wb.save(output_path)
            wb.close()

            loaded = openpyxl.load_workbook(output_path, data_only=True)
            ws = loaded.active
            self.assertEqual(ws["L1"].value, "库存销量按季节分布")
            self.assertEqual([ws.cell(2, col).value for col in range(12, 20)], [
                "季号",
                "SKC",
                "库存",
                "销售",
                "历史累计销量",
                "折扣",
                "售罄率",
                "历史累计售罄率",
            ])
            self.assertEqual([ws.cell(row, 12).value for row in range(3, 9)], [
                "23SS",
                "24FW",
                "23SS-24FW汇总",
                "26SS",
                "25SS-26FW汇总",
                "全部季节总计",
            ])
            self.assertTrue(ws["L5"].font.bold)
            self.assertEqual(ws["P5"].value, 30)
            self.assertAlmostEqual(ws["Q5"].value, _season_discount_fraction(6.8))
            self.assertEqual(ws["Q5"].number_format, "0%")
            self.assertAlmostEqual(ws["S5"].value, 30 / (30 + 5) * 100)
            loaded.close()


if __name__ == "__main__":
    unittest.main()
