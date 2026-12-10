"""Axis ID contracts exercised through the public chart creation and save API."""

from datetime import date
from io import BytesIO
from zipfile import ZipFile

import pytest
from lxml import etree

from pptx import Presentation
from pptx.chart.data import BubbleChartData, CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

CATEGORY_TYPES = (
    "AREA",
    "AREA_STACKED",
    "AREA_STACKED_100",
    "BAR_CLUSTERED",
    "BAR_STACKED",
    "BAR_STACKED_100",
    "COLUMN_CLUSTERED",
    "COLUMN_STACKED",
    "COLUMN_STACKED_100",
    "LINE",
    "LINE_MARKERS",
    "LINE_MARKERS_STACKED",
    "LINE_MARKERS_STACKED_100",
    "LINE_STACKED",
    "LINE_STACKED_100",
    "RADAR",
    "RADAR_FILLED",
    "RADAR_MARKERS",
    "PIE",
    "PIE_EXPLODED",
    "DOUGHNUT",
    "DOUGHNUT_EXPLODED",
)
XY_TYPES = (
    "XY_SCATTER",
    "XY_SCATTER_LINES",
    "XY_SCATTER_LINES_NO_MARKERS",
    "XY_SCATTER_SMOOTH",
    "XY_SCATTER_SMOOTH_NO_MARKERS",
)
BUBBLE_TYPES = ("BUBBLE", "BUBBLE_THREE_D_EFFECT")
CATEGORY_AXIS_TYPES = tuple(
    name for name in CATEGORY_TYPES if name.startswith(("AREA", "BAR", "COLUMN", "LINE"))
)
NS = {"c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}


@pytest.mark.parametrize("chart_type", CATEGORY_TYPES + XY_TYPES + BUBBLE_TYPES)
def test_saved_chart_axis_ids_are_valid_and_resolve(chart_type):
    _assert_saved_axes(chart_type, "text")


@pytest.mark.parametrize("chart_type", CATEGORY_AXIS_TYPES)
@pytest.mark.parametrize("categories", ["date", "multi"])
def test_saved_category_axis_variants_have_valid_ids(chart_type, categories):
    _assert_saved_axes(chart_type, categories)


def _assert_saved_axes(chart_type, categories):
    if chart_type in BUBBLE_TYPES:
        data = BubbleChartData()
        data.add_series("Synthetic").add_data_point(1, 2, 3)
    elif chart_type in XY_TYPES:
        data = XyChartData()
        data.add_series("Synthetic").add_data_point(1, 2)
    else:
        data = CategoryChartData()
        if categories == "multi":
            data.categories.add_category("Region").add_sub_category("North")
        else:
            data.categories = [date(2026, 1, 1)] if categories == "date" else ["North"]
        data.add_series("Synthetic", (3,))

    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    slide.shapes.add_chart(
        getattr(XL_CHART_TYPE, chart_type),
        Inches(1),
        Inches(1),
        Inches(8),
        Inches(5),
        data,
    )
    stream = BytesIO()
    presentation.save(stream)
    with ZipFile(stream) as package:
        root = etree.fromstring(package.read("ppt/charts/chart1.xml"))

    plot_area = root.find(".//c:plotArea", NS)
    axes = plot_area.xpath("./c:catAx | ./c:dateAx | ./c:serAx | ./c:valAx", namespaces=NS)
    declared = [axis.find("c:axId", NS).get("val") for axis in axes]
    references = plot_area.xpath("./*/c:axId/@val", namespaces=NS)
    # The remaining axId elements belong to axis declarations themselves.
    plot_references = [
        child.get("val")
        for plot in plot_area
        if plot not in axes
        for child in plot.findall("c:axId", NS)
    ]
    crosses = [axis.find("c:crossAx", NS).get("val") for axis in axes]
    expected_axis_count = 0 if chart_type.startswith(("PIE", "DOUGHNUT")) else 2
    assert len(axes) == expected_axis_count
    assert len(set(declared)) == len(declared)
    assert len(plot_references) == expected_axis_count
    assert set(plot_references) == set(declared)
    assert set(crosses) == set(declared)
    for axis_id, cross_id in zip(declared, crosses):
        assert cross_id != axis_id
        assert crosses[declared.index(cross_id)] == axis_id
    # XML Schema unsignedInt plus Office's stricter signed-32-bit upper bound.
    assert all(0 <= int(value) <= 2147483647 for value in references + crosses)
    stream.seek(0)
    reopened = Presentation(stream)
    assert len(reopened.slides) == 1
    assert len(reopened.slides[0].shapes[0].chart.series) == 1
