//! `chartN.xml` reader: chart kind, series, axes, legend and data labels,
//! plus the cached value / category extraction the renderer plots from.

use super::*;

pub(crate) const CHART_TYPE_NAMES: [&str; 10] = [
    "barChart",
    "lineChart",
    "pieChart",
    "doughnutChart",
    "areaChart",
    "scatterChart",
    "radarChart",
    "bubbleChart",
    "stockChart",
    "surfaceChart",
];

/// Office 2016+ chartEx layout identifiers (`cx:series/@layoutId`).
pub(crate) const CHART_EX_LAYOUT_IDS: [&str; 8] = [
    "waterfall",
    "treemap",
    "sunburst",
    "histogram",
    "boxWhisker",
    "funnel",
    "paretoLine",
    "regionMap",
];

/// Full `c:trendline` specification parsed from a classic chart series.
#[derive(Clone, Debug, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct TrendlineSpec {
    #[serde(rename = "type")]
    pub trendline_type: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub order: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub period: Option<u32>,
    #[serde(skip_serializing_if = "is_false")]
    pub disp_r_sqr: bool,
    #[serde(skip_serializing_if = "is_false")]
    pub disp_eq: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub forward: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub backward: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub intercept: Option<f64>,
}

/// Full `c:errBars` specification parsed from a classic chart series.
#[derive(Clone, Debug, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct ErrorBarsSpec {
    pub dir: String,
    pub bar_type: String,
    pub val_type: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub val: Option<f64>,
    #[serde(skip_serializing_if = "is_false")]
    pub no_end_cap: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub plus_values: Option<Vec<f64>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub minus_values: Option<Vec<f64>>,
}

/// Wire payload carried in `ChartSeries.trendline` when advanced trendline
/// options, error bars, bubble sizes, or chartEx waterfall subtotals exist.
#[derive(Clone, Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
struct SeriesAnalyticsEnvelope {
    #[serde(skip_serializing_if = "Option::is_none")]
    trendline: Option<TrendlineSpec>,
    #[serde(skip_serializing_if = "Option::is_none")]
    err_bars: Option<Vec<ErrorBarsSpec>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    bubble_sizes: Option<Vec<f64>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    subtotals: Option<Vec<usize>>,
}

/// 3D plot elements fold onto their flat pipeline at parse time (flat 2D
/// projection of the right chart type); the wire only carries the 2D name.
/// `surface3DChart` stays unmapped for backwards compatibility with existing
/// 3D fallback expectations.
pub(crate) const CHART_TYPE_3D_FOLDS: [(&str, &str); 4] = [
    ("bar3DChart", "barChart"),
    ("line3DChart", "lineChart"),
    ("pie3DChart", "pieChart"),
    ("area3DChart", "areaChart"),
];

/// The 2D wire name of a plot element, folding 3D variants.
pub(crate) fn flat_plot_name(node: Node<'_, '_>) -> Option<&'static str> {
    let name = node.tag_name().name();
    CHART_TYPE_NAMES
        .iter()
        .copied()
        .find(|flat| *flat == name)
        .or_else(|| {
            CHART_TYPE_3D_FOLDS
                .iter()
                .find(|(three_d, _)| *three_d == name)
                .map(|(_, flat)| *flat)
        })
}

pub(crate) fn read_chart(
    archive: &mut ZipArchive<File>,
    chart_path: &str,
    colors: &ColorContext,
    formats: &mut SourceFormats,
) -> Result<ChartMetadata, SidecarError> {
    let xml = read_xml(archive, chart_path)?;
    let document = parse_document(&xml, chart_path)?;
    Ok(chart_metadata(&document, colors, &mut |reference| {
        formats.first_cell_format(archive, reference)
    }))
}

/// Number format of the first cell behind a `c:f` reference (None when the
/// cells are General/text or the reference cannot be resolved).
pub(crate) type SourceFormatLookup<'a> = dyn FnMut(&str) -> Option<String> + 'a;

/// Format candidates behind a `sourceLinked="1"` numFmt, taken from the
/// first series the way Excel does: its source cells, then its numCache.
#[derive(Default)]
pub(crate) struct LinkedFormats {
    value_source: Option<String>,
    value_cache: Option<String>,
    category_source: Option<String>,
    category_cache: Option<String>,
}

impl LinkedFormats {
    fn from_first_series(
        series: Option<Node<'_, '_>>,
        lookup: &mut SourceFormatLookup<'_>,
    ) -> Self {
        let Some(series) = series else {
            return Self::default();
        };
        let value_node = direct_child(series, "val").or_else(|| direct_child(series, "yVal"));
        let category_node = direct_child(series, "cat").or_else(|| direct_child(series, "xVal"));
        Self {
            value_source: value_node
                .and_then(formula_ref)
                .and_then(|reference| lookup(&reference)),
            value_cache: value_node.and_then(cache_format_code),
            category_source: category_node
                .filter(is_numeric_ref)
                .and_then(formula_ref)
                .and_then(|reference| lookup(&reference)),
            category_cache: category_node.and_then(cache_format_code),
        }
    }

    /// The attribute's formatCode unless it is source-linked, in which case
    /// the source cells win, then the cache, then the (stale) literal.
    fn resolve(&self, num_fmt: Option<Node<'_, '_>>, category: bool) -> Option<String> {
        let node = num_fmt?;
        let literal = node.attribute("formatCode").map(ToOwned::to_owned);
        if !matches!(node.attribute("sourceLinked"), Some("1") | Some("true")) {
            return literal;
        }
        let (source, cache) = if category {
            (&self.category_source, &self.category_cache)
        } else {
            (&self.value_source, &self.value_cache)
        };
        source.clone().or_else(|| cache.clone()).or(literal)
    }
}

/// The series a plot axis scales: the first c:ser of the plot group that
/// lists the axis's c:axId (a combo's secondary axis has its own group).
fn axis_series<'a>(document: &'a Document<'a>, axis: Node<'a, 'a>) -> Option<Node<'a, 'a>> {
    let id = direct_child(axis, "axId")?.attribute("val")?;
    document
        .descendants()
        .filter(|node| flat_plot_name(*node).is_some())
        .find(|plot| {
            plot.children()
                .any(|child| child.has_tag_name("axId") && child.attribute("val") == Some(id))
        })
        .and_then(|plot| plot.children().find(|child| child.has_tag_name("ser")))
}

/// strRef categories are text: their cells' number format does not apply.
fn is_numeric_ref(node: &Node<'_, '_>) -> bool {
    node.descendants().any(|child| child.has_tag_name("numRef"))
}

/// Every `c:f` reference in a chart part, so the source-format lookup can be
/// warmed in one worksheet pass instead of one prefix scan per reference.
pub(crate) fn chart_formula_references(
    archive: &mut ZipArchive<File>,
    chart_path: &str,
) -> Vec<String> {
    let Ok(xml) = read_xml(archive, chart_path) else {
        return Vec::new();
    };
    let Ok(document) = parse_document(&xml, chart_path) else {
        return Vec::new();
    };
    document
        .descendants()
        .filter(|node| node.is_element() && node.has_tag_name("f"))
        .filter_map(|node| node.text())
        .filter(|value| !value.is_empty())
        .map(ToOwned::to_owned)
        .collect()
}

/// Font shorthand of a node's c:txPr//a:defRPr: size, bold, solid fill.
pub(crate) fn text_style(parent: Node<'_, '_>, colors: &ColorContext) -> Option<ChartTitleStyle> {
    let def = direct_child(parent, "txPr")?
        .descendants()
        .find(|child| child.has_tag_name("defRPr"))?;
    Some(ChartTitleStyle {
        size: def
            .attribute("sz")
            .and_then(|value| value.parse::<f64>().ok())
            .map(|value| value / 100.0),
        bold: def
            .attribute("b")
            .map(|value| value == "1" || value == "true"),
        color: drawing_fill_color(def, colors),
    })
}

pub(crate) fn chart_metadata(
    document: &Document<'_>,
    colors: &ColorContext,
    lookup: &mut SourceFormatLookup<'_>,
) -> ChartMetadata {
    if is_chart_ex(document) {
        return parse_chart_ex(document, colors, lookup);
    }
    let chart_types = CHART_TYPE_NAMES
        .iter()
        .filter(|name| {
            document
                .descendants()
                .any(|node| flat_plot_name(node) == Some(**name))
        })
        .map(|name| (*name).to_owned())
        .collect::<Vec<_>>();
    // Only the chart-level title — axes carry their own c:title deeper down.
    let chart_node = document
        .descendants()
        .find(|node| node.has_tag_name("chart"));
    let title_node = chart_node.and_then(|chart| direct_child(chart, "title"));
    let explicit_title = title_node
        .map(|node| {
            let rich = node
                .descendants()
                .filter(|child| child.has_tag_name("t"))
                .filter_map(|child| child.text())
                .collect::<String>();
            if !rich.is_empty() {
                return rich;
            }
            // Cell-linked title (<c:tx><c:strRef>): the strCache <c:v> holds
            // the cached cell text — show that instead of a placeholder (#181)
            node.descendants()
                .filter(|child| child.has_tag_name("v"))
                .filter_map(|child| child.text())
                .collect::<String>()
        })
        .filter(|value| !value.is_empty());
    let auto_title_deleted = chart_node
        .and_then(|chart| direct_child(chart, "autoTitleDeleted"))
        .and_then(|node| node.attribute("val"))
        .is_some_and(|value| value == "1" || value == "true");
    let bar_direction = document
        .descendants()
        .find(|node| node.has_tag_name("barDir"))
        .and_then(|node| node.attribute("val"))
        .map(ToOwned::to_owned);
    let series_nodes = document
        .descendants()
        .filter(|node| node.has_tag_name("ser"))
        .collect::<Vec<_>>();
    let sole_series_named = matches!(&series_nodes[..],
        [only] if direct_child(*only, "tx").and_then(first_cached_value).is_some());
    let linked = LinkedFormats::from_first_series(series_nodes.first().copied(), lookup);
    let mut series = series_nodes
        .iter()
        .enumerate()
        .map(|(index, node)| parse_chart_series(*node, index, colors, lookup))
        .collect::<Vec<_>>();
    trim_blank_tail(&mut series);
    // Excel's title rules: explicit text wins; a deleted auto title (or no
    // <c:title> at all) means no title; a present-but-empty <c:title> shows
    // the auto title — the sole series' name, else the "Chart Title"
    // placeholder. An empty string means "no title" on the wire.
    let title = match explicit_title {
        Some(text) => text,
        None if auto_title_deleted || title_node.is_none() => String::new(),
        None => match &series[..] {
            [only] if sole_series_named => only.name.clone(),
            _ => "Chart Title".into(),
        },
    };
    let (x_axis, y_axis, secondary_y_axis) = axis_infos(
        document,
        colors,
        &linked,
        series_nodes.first().copied(),
        lookup,
    );
    let area_fill = |node: Option<Node<'_, '_>>| {
        node.and_then(|node| direct_child(node, "spPr"))
            .and_then(|sppr| area_fill_color(sppr, colors))
    };
    let chart_area_fill = area_fill(Some(document.root_element()));
    let plot_area_fill = area_fill(chart_node.and_then(|chart| direct_child(chart, "plotArea")));
    let title_style = title_node.and_then(|node| text_style(node, colors));
    let data_label_style = data_labels_node(document).and_then(|node| text_style(node, colors));
    ChartMetadata {
        chart_types,
        bar_direction,
        title,
        legend: legend_position(document),
        data_labels: data_labels(document),
        data_label_position: data_label_position(document),
        data_label_format: data_label_format(document, &linked),
        axis_titles: axis_titles(document),
        grouping: plot_grouping(document),
        gridlines: value_axis(document).map(|axis| direct_child(axis, "majorGridlines").is_some()),
        value_axis: value_axis_bounds(document),
        category_axis_format: category_axis_format(document, &linked),
        gap_width_pct: plot_val_attribute(document, "barChart", "gapWidth"),
        hole_size_pct: plot_val_attribute(document, "doughnutChart", "holeSize"),
        x_axis,
        y_axis,
        scatter_style: document
            .descendants()
            .find(|node| node.has_tag_name("scatterStyle"))
            .and_then(|node| node.attribute("val"))
            .map(ToOwned::to_owned),
        // Direct child only: c:ser/c:marker (a symbol container) must not
        // register as the plot flag. CT_Boolean: a bare <c:marker/> is true.
        line_markers: document
            .descendants()
            .find(|node| node.has_tag_name("lineChart") || node.has_tag_name("line3DChart"))
            .and_then(|plot| direct_child(plot, "marker"))
            .map(|node| !matches!(node.attribute("val"), Some("0") | Some("false"))),
        secondary_y_axis,
        disp_blanks_as: chart_node
            .and_then(|chart| direct_child(chart, "dispBlanksAs"))
            .and_then(|node| node.attribute("val"))
            .filter(|value| matches!(*value, "gap" | "zero" | "span"))
            .map(ToOwned::to_owned),
        title_style,
        chart_area_fill,
        plot_area_fill,
        data_label_style,
        series,
    }
}

/// Excel ends the plot at the last populated point: a trailing run whose
/// categories are blank and whose cached values are all blank or zero (a
/// template's pre-sized empty rows) gets no slots, no axis labels.
pub(crate) fn trim_blank_tail(series_list: &mut [ChartSeries]) {
    let has_categories = series_list.iter().any(|series| {
        series
            .categories
            .iter()
            .any(|label| !label.trim().is_empty())
    });
    if !has_categories {
        return;
    }
    let len = series_list
        .iter()
        .map(|series| series.values.len().max(series.categories.len()))
        .max()
        .unwrap_or(0);
    let occupied = |index: usize| {
        series_list.iter().any(|series| {
            series
                .categories
                .get(index)
                .is_some_and(|label| !label.trim().is_empty())
                // Blank cache slots hold a 0 filler, so nonzero means data.
                || series.values.get(index).is_some_and(|value| *value != 0.0)
        })
    };
    let keep = (0..len)
        .rev()
        .find(|index| occupied(*index))
        .map_or(1, |index| index + 1);
    if keep >= len {
        return;
    }
    for series in series_list {
        series.categories.truncate(keep);
        series.values.truncate(keep);
        if let Some(blanks) = series.blanks.take() {
            let kept: Vec<usize> = blanks.into_iter().filter(|index| *index < keep).collect();
            series.blanks = (!kept.is_empty()).then_some(kept);
        }
        if let Some(groups) = series.category_groups.take() {
            let kept: Vec<CategoryGroup> = groups
                .into_iter()
                .filter_map(|mut group| {
                    group.end = group.end.min(keep);
                    (group.start < group.end).then_some(group)
                })
                .collect();
            series.category_groups = (!kept.is_empty()).then_some(kept);
        }
    }
}

/// All plot axes keyed by side: axPos b/t → X, l/r → Y. Falls back to the
/// element kind (catAx → X, valAx → Y) when axPos is missing.
pub(crate) fn axis_infos<'a>(
    document: &'a Document<'a>,
    colors: &ColorContext,
    linked: &LinkedFormats,
    first_series: Option<Node<'a, 'a>>,
    lookup: &mut SourceFormatLookup<'_>,
) -> (Option<AxisInfo>, Option<AxisInfo>, Option<AxisInfo>) {
    // Scatter plots have two valAx: the bottom one scales xVal, so it
    // takes the category-side source format.
    let has_category_axis = document
        .descendants()
        .any(|node| node.has_tag_name("catAx") || node.has_tag_name("dateAx"));
    let mut x_axis = None;
    let mut left_axes: Vec<AxisInfo> = Vec::new();
    // (info, is value axis) — only value axes qualify as the secondary scale.
    let mut right_axes: Vec<(AxisInfo, bool)> = Vec::new();
    for axis in document.descendants().filter(|node| {
        ["catAx", "dateAx", "valAx"]
            .iter()
            .any(|name| node.has_tag_name(*name))
    }) {
        let position = direct_child(axis, "axPos").and_then(|node| node.attribute("val"));
        let is_x = match position {
            Some("b") | Some("t") => true,
            Some("l") | Some("r") => false,
            _ => axis.has_tag_name("catAx") || axis.has_tag_name("dateAx"),
        };
        // An axis scaled by another group's series (combo secondary axis)
        // links to that series' cells, not the first series'.
        let own_formats = axis_series(document, axis)
            .filter(|series| Some(*series) != first_series)
            .map(|series| LinkedFormats::from_first_series(Some(series), lookup));
        let formats = own_formats.as_ref().unwrap_or(linked);
        let scaling = direct_child(axis, "scaling");
        let bound = |name: &str| {
            scaling
                .and_then(|node| direct_child(node, name))
                .and_then(|node| node.attribute("val"))
                .and_then(|value| value.parse::<f64>().ok())
        };
        let font_size = |node: Node<'_, '_>| {
            node.descendants()
                .filter(|child| child.has_tag_name("defRPr") || child.has_tag_name("rPr"))
                .find_map(|child| child.attribute("sz"))
                .and_then(|value| value.parse::<f64>().ok())
                .map(|value| value / 100.0)
        };
        let label_props = direct_child(axis, "txPr").and_then(|txpr| {
            txpr.descendants()
                .find(|child| child.has_tag_name("defRPr"))
        });
        let display_units = direct_child(axis, "dispUnits");
        let display_unit = display_units.and_then(|units| {
            direct_child(units, "builtInUnit")
                .and_then(|node| node.attribute("val"))
                .and_then(builtin_display_unit)
                .map(|(divisor, _)| divisor)
                .or_else(|| {
                    direct_child(units, "custUnit")
                        .and_then(|node| node.attribute("val"))
                        .and_then(|value| value.parse::<f64>().ok())
                        .filter(|value| *value > 0.0)
                })
        });
        let info = AxisInfo {
            // Rich text, else the cell-linked strCache <c:v>; a truly empty
            // <c:title> is Excel's auto axis title — the "Axis Title"
            // placeholder.
            title: direct_child(axis, "title").map(|node| {
                let rich = node
                    .descendants()
                    .filter(|child| child.has_tag_name("t"))
                    .filter_map(|child| child.text())
                    .collect::<String>();
                if !rich.is_empty() {
                    return rich;
                }
                let cached = node
                    .descendants()
                    .filter(|child| child.has_tag_name("v"))
                    .filter_map(|child| child.text())
                    .collect::<String>();
                if cached.is_empty() {
                    "Axis Title".into()
                } else {
                    cached
                }
            }),
            min: bound("min"),
            max: bound("max"),
            major_unit: direct_child(axis, "majorUnit")
                .and_then(|node| node.attribute("val"))
                .and_then(|value| value.parse::<f64>().ok()),
            // Source side by axis kind, not position: a horizontal bar's
            // category axis sits on the left and its value axis below.
            num_fmt: formats
                .resolve(
                    direct_child(axis, "numFmt"),
                    axis.has_tag_name("catAx")
                        || axis.has_tag_name("dateAx")
                        || (is_x && !has_category_axis),
                )
                .filter(|code| !code.is_empty() && code != "General"),
            major_gridlines: direct_child(axis, "majorGridlines").is_some(),
            // CT_Boolean: a bare <c:delete/> means true.
            hidden: direct_child(axis, "delete")
                .is_some_and(|node| !matches!(node.attribute("val"), Some("0") | Some("false"))),
            reversed: scaling
                .and_then(|node| direct_child(node, "orientation"))
                .and_then(|node| node.attribute("val"))
                == Some("maxMin"),
            position: position
                .filter(|side| matches!(*side, "l" | "r" | "t" | "b"))
                .map(ToOwned::to_owned),
            label_size: direct_child(axis, "txPr").and_then(font_size),
            label_color: label_props.and_then(|props| drawing_fill_color(props, colors)),
            title_size: direct_child(axis, "title").and_then(font_size),
            title_color: direct_child(axis, "title").and_then(|title| {
                title
                    .descendants()
                    .filter(|child| child.has_tag_name("defRPr") || child.has_tag_name("rPr"))
                    .find_map(|props| drawing_fill_color(props, colors))
            }),
            display_unit,
            // Excel only draws the unit label when c:dispUnitsLbl is present;
            // rich text wins, else the built-in unit's English name.
            display_unit_label: display_units
                .filter(|_| display_unit.is_some())
                .and_then(|units| direct_child(units, "dispUnitsLbl"))
                .map(|label| {
                    let rich = label
                        .descendants()
                        .filter(|child| child.has_tag_name("t"))
                        .filter_map(|child| child.text())
                        .collect::<String>();
                    if !rich.is_empty() {
                        return rich;
                    }
                    direct_child(display_units.unwrap_or(label), "builtInUnit")
                        .and_then(|node| node.attribute("val"))
                        .and_then(builtin_display_unit)
                        .map_or_else(String::new, |(_, name)| name.to_owned())
                })
                .filter(|text| !text.is_empty()),
        };
        if is_x {
            if x_axis.is_none() {
                x_axis = Some(info);
            }
        } else if position == Some("l") {
            left_axes.push(info);
        } else {
            right_axes.push((info, axis.has_tag_name("valAx")));
        }
    }
    // The left axis is the primary scale regardless of document order; the
    // secondary scale is the first remaining right VALUE axis.
    let mut right_values = right_axes
        .into_iter()
        .filter(|(_, is_value)| *is_value)
        .map(|(info, _)| info);
    let (y_axis, secondary_y_axis) = match left_axes.into_iter().next() {
        Some(left) => (Some(left), right_values.next()),
        None => (right_values.next(), right_values.next()),
    };
    (x_axis, y_axis, secondary_y_axis)
}

/// c:builtInUnit divisor and the label Excel shows for it.
pub(crate) fn builtin_display_unit(value: &str) -> Option<(f64, &'static str)> {
    Some(match value {
        "hundreds" => (1e2, "Hundreds"),
        "thousands" => (1e3, "Thousands"),
        "tenThousands" => (1e4, "x 10000"),
        "hundredThousands" => (1e5, "x 100000"),
        "millions" => (1e6, "Millions"),
        "tenMillions" => (1e7, "x 10000000"),
        "hundredMillions" => (1e8, "x 100000000"),
        "billions" => (1e9, "Billions"),
        "trillions" => (1e12, "Trillions"),
        _ => return None,
    })
}

/// Scatter plots carry two valAx (X on the bottom, Y on the left); the left
/// one is the value axis the metadata (gridlines/bounds) should describe.
pub(crate) fn value_axis<'a>(document: &'a Document<'a>) -> Option<Node<'a, 'a>> {
    let axes: Vec<_> = document
        .descendants()
        .filter(|node| node.has_tag_name("valAx"))
        .collect();
    axes.iter()
        .find(|axis| {
            direct_child(**axis, "axPos").and_then(|node| node.attribute("val")) == Some("l")
        })
        .or_else(|| axes.first())
        .copied()
}

pub(crate) fn category_axis_format(
    document: &Document<'_>,
    linked: &LinkedFormats,
) -> Option<String> {
    let axis = document
        .descendants()
        .find(|node| node.has_tag_name("catAx") || node.has_tag_name("dateAx"))?;
    linked.resolve(direct_child(axis, "numFmt"), true)
}

pub(crate) fn value_axis_bounds(document: &Document<'_>) -> Option<ValueAxisBounds> {
    let scaling = direct_child(value_axis(document)?, "scaling")?;
    let bound = |name: &str| {
        direct_child(scaling, name)
            .and_then(|node| node.attribute("val"))
            .and_then(|value| value.parse::<f64>().ok())
    };
    let min = bound("min");
    let max = bound("max");
    (min.is_some() || max.is_some()).then_some(ValueAxisBounds { min, max })
}

pub(crate) fn plot_val_attribute(document: &Document<'_>, plot: &str, name: &str) -> Option<u32> {
    let plot = document
        .descendants()
        .find(|node| node.has_tag_name(plot))?;
    direct_child(plot, name)
        .and_then(|node| node.attribute("val"))
        .and_then(|value| value.parse::<u32>().ok())
}

pub(crate) fn legend_position(document: &Document<'_>) -> String {
    let Some(legend) = document
        .descendants()
        .find(|node| node.has_tag_name("legend"))
    else {
        return "none".into();
    };
    match direct_child(legend, "legendPos").and_then(|node| node.attribute("val")) {
        Some("b") => "bottom",
        Some("t") => "top",
        Some("l") => "left",
        // "r", "tr", or absent all render on the right, the OOXML default.
        _ => "right",
    }
    .into()
}

/// The dLbls node the single-mode metadata reads. Plot-level wins, unless it
/// resolves to no labels while the first series' own dLbls shows some —
/// per-series dLbls override the plot default in Excel, so an all-zero plot
/// element must not hide labels a series switched on.
pub(crate) fn data_labels_node<'a>(document: &'a Document<'a>) -> Option<Node<'a, 'a>> {
    let plot_labels = document
        .descendants()
        .find(|node| flat_plot_name(*node).is_some())
        .and_then(|plot| direct_child(plot, "dLbls"));
    let series_labels = document
        .descendants()
        .find(|node| node.has_tag_name("ser"))
        .and_then(|series| direct_child(series, "dLbls"));
    match (plot_labels, series_labels) {
        (Some(plot), Some(series))
            if data_labels_mode(plot) == "none" && data_labels_mode(series) != "none" =>
        {
            Some(series)
        }
        (Some(plot), _) => Some(plot),
        (None, series) => series,
    }
}

pub(crate) fn data_labels_mode(labels: Node<'_, '_>) -> &'static str {
    let shown = |name: &str| {
        direct_child(labels, name)
            .and_then(|node| node.attribute("val"))
            .is_some_and(|value| value == "1" || value == "true")
    };
    if shown("delete") {
        return "none";
    }
    match (shown("showCatName"), shown("showVal"), shown("showPercent")) {
        (true, true, true) => "category-value-percent",
        (true, _, true) => "category-percent",
        (_, _, true) => "percent",
        (_, true, _) => "value",
        _ => "none",
    }
}

pub(crate) fn data_labels(document: &Document<'_>) -> Option<String> {
    Some(data_labels_mode(data_labels_node(document)?).into())
}

pub(crate) fn data_label_position(document: &Document<'_>) -> Option<String> {
    let position = direct_child(data_labels_node(document)?, "dLblPos")?.attribute("val")?;
    match position {
        "ctr" => Some("center".into()),
        "inEnd" => Some("inside-end".into()),
        "outEnd" => Some("outside-end".into()),
        _ => None,
    }
}

pub(crate) fn data_label_format(document: &Document<'_>, linked: &LinkedFormats) -> Option<String> {
    linked.resolve(direct_child(data_labels_node(document)?, "numFmt"), false)
}

pub(crate) fn axis_titles(document: &Document<'_>) -> Option<AxisTitles> {
    let title_of = |names: &[&str]| -> Option<String> {
        let axis = names
            .iter()
            .find_map(|name| document.descendants().find(|node| node.has_tag_name(*name)))?;
        let text = direct_child(axis, "title")?
            .descendants()
            .filter(|node| node.has_tag_name("t"))
            .filter_map(|node| node.text())
            .collect::<String>();
        (!text.is_empty()).then_some(text)
    };
    let category = title_of(&["catAx", "dateAx"]);
    let value = title_of(&["valAx"]);
    if category.is_none() && value.is_none() {
        return None;
    }
    Some(AxisTitles { category, value })
}

pub(crate) fn plot_grouping(document: &Document<'_>) -> Option<String> {
    let plot = document.descendants().find(|node| {
        matches!(
            flat_plot_name(*node),
            Some("barChart") | Some("areaChart") | Some("lineChart")
        )
    })?;
    direct_child(plot, "grouping")
        .and_then(|node| node.attribute("val"))
        .filter(|value| {
            matches!(
                *value,
                "clustered" | "stacked" | "percentStacked" | "standard"
            )
        })
        .map(ToOwned::to_owned)
}

pub(crate) fn parse_chart_series(
    series: Node<'_, '_>,
    index: usize,
    colors: &ColorContext,
    lookup: &mut SourceFormatLookup<'_>,
) -> ChartSeries {
    // Unnamed series get Excel's global Series1..N numbering. A cell-linked
    // name without a strCache keeps its reference for renderer-side lookup.
    let tx = direct_child(series, "tx");
    let cached_name = tx.and_then(first_cached_value);
    let name_ref = match &cached_name {
        Some(_) => None,
        None => tx.and_then(formula_ref),
    };
    let name = cached_name.unwrap_or_else(|| format!("Series{}", index + 1));
    // Explicit series fill/line color, else the theme accent cycle Excel uses
    // for automatic chart colors — keyed by c:idx, not document position.
    let accent_index = direct_child(series, "idx")
        .and_then(|node| node.attribute("val"))
        .and_then(|value| value.parse::<usize>().ok())
        .unwrap_or(index);
    let color = direct_child(series, "spPr")
        .and_then(|sppr| drawing_fill_color(sppr, colors))
        .or_else(|| theme_accent(colors, accent_index % 6 + 1).map(|base| tint_to_hex(base, 0.0)));
    let category_node = direct_child(series, "cat").or_else(|| direct_child(series, "xVal"));
    let categories = category_node
        .map(|node| {
            cached_points(node)
                .into_iter()
                .map(Option::unwrap_or_default)
                .collect()
        })
        .unwrap_or_default();
    let categories_ref = category_node.and_then(formula_ref);
    // No numCache formatCode (Numbers, openpyxl): the source cells' format is
    // what Excel would show on linked labels and axes.
    let category_format = category_node.and_then(cache_format_code).or_else(|| {
        category_node
            .filter(is_numeric_ref)
            .and(categories_ref.as_deref())
            .and_then(|reference| lookup(reference))
    });
    let value_node = direct_child(series, "val").or_else(|| direct_child(series, "yVal"));
    let values_ref = value_node.and_then(formula_ref);
    let value_points = value_node.map(cached_points).unwrap_or_default();
    let mut values = Vec::with_capacity(value_points.len());
    let mut blanks = Vec::new();
    for (point_index, point) in value_points.iter().enumerate() {
        match point
            .as_deref()
            .and_then(|value| value.trim().parse::<f64>().ok())
            .filter(|value| value.is_finite())
        {
            Some(value) => values.push(value),
            // Blank or non-numeric (#N/A) cache slot: hold the position with
            // a 0 and let the renderer apply c:dispBlanksAs.
            None => {
                values.push(0.0);
                blanks.push(point_index);
            }
        }
    }
    let number_format = value_node.and_then(cache_format_code).or_else(|| {
        values_ref
            .as_deref()
            .and_then(|reference| lookup(reference))
    });
    let trendline_spec = parse_trendline_spec(series);
    let err_bars_specs = parse_error_bars_specs(series);
    let bubble_sizes = direct_child(series, "bubbleSize").map(|node| {
        cached_points(node)
            .into_iter()
            .map(|point| {
                point
                    .as_deref()
                    .and_then(|v| v.trim().parse::<f64>().ok())
                    .filter(|v| v.is_finite())
                    .unwrap_or(1.0)
            })
            .collect::<Vec<_>>()
    });
    let trendline = encode_series_analytics(
        trendline_spec,
        (!err_bars_specs.is_empty()).then_some(err_bars_specs),
        bubble_sizes.filter(|sizes| !sizes.is_empty()),
        None,
    );
    let explosion_pct = direct_child(series, "explosion")
        .and_then(|node| node.attribute("val"))
        .and_then(|value| value.parse::<u32>().ok());
    let point_colors = data_points(series)
        .filter_map(|(index, point)| {
            Some(PointColor {
                index,
                color: direct_child(point, "spPr")
                    .and_then(|sppr| drawing_fill_color(sppr, colors))?,
            })
        })
        .collect::<Vec<_>>();
    let point_explosions = data_points(series)
        .filter_map(|(index, point)| {
            Some(PointExplosion {
                index,
                pct: direct_child(point, "explosion")?
                    .attribute("val")?
                    .parse::<u32>()
                    .ok()?,
            })
        })
        .collect::<Vec<_>>();
    let line = direct_child(series, "spPr")
        .and_then(|sppr| sppr.children().find(|node| node.has_tag_name("ln")));
    // 3-D line/area series are filled ribbons whose outline is noFill by
    // design; folded onto the flat pipeline they must still stroke with
    // their fill color, so the noFill outline is not an empty line here.
    let filled_ribbon = series
        .parent()
        .is_some_and(|plot| plot.has_tag_name("line3DChart") || plot.has_tag_name("area3DChart"));
    let line_color = line.and_then(|ln| {
        if ln.children().any(|node| node.has_tag_name("noFill")) {
            return (!filled_ribbon).then(|| "none".into());
        }
        drawing_fill_color(ln, colors)
    });
    let line_width = line
        .and_then(|ln| ln.attribute("w"))
        .and_then(|value| value.parse::<f64>().ok())
        .map(|emu| emu / 12700.0 * (96.0 / 72.0));
    let smooth = direct_child(series, "smooth")
        .and_then(|node| node.attribute("val"))
        .map(|value| value == "1" || value == "true");
    let marker = direct_child(series, "marker")
        .and_then(|node| direct_child(node, "symbol"))
        .and_then(|node| node.attribute("val"))
        .map(ToOwned::to_owned);
    let plot = series
        .parent()
        .and_then(flat_plot_name)
        .map(ToOwned::to_owned);
    let series_labels = direct_child(series, "dLbls");
    let data_labels = series_labels
        .or_else(|| series.parent().and_then(|plot| direct_child(plot, "dLbls")))
        .map(|labels| data_labels_mode(labels).to_owned());
    let point_labels = series_labels
        .map(point_labels)
        .filter(|labels| !labels.is_empty());
    ChartSeries {
        name,
        name_ref,
        categories,
        values,
        blanks: (!blanks.is_empty()).then_some(blanks),
        number_format,
        category_format,
        color,
        trendline,
        values_ref,
        categories_ref,
        point_colors: (!point_colors.is_empty()).then_some(point_colors),
        explosion_pct,
        point_explosions: (!point_explosions.is_empty()).then_some(point_explosions),
        line_color,
        line_width,
        smooth,
        marker,
        category_groups: category_node.and_then(category_groups),
        plot,
        data_labels,
        point_labels,
    }
}

/// `c:dLbl` entries of a dLbls node. manualLayout x/y default to
/// `factor` mode: an offset from the default label anchor.
pub(crate) fn point_labels(labels: Node<'_, '_>) -> Vec<PointLabel> {
    labels
        .children()
        .filter(|node| node.has_tag_name("dLbl"))
        .filter_map(|label| {
            let index = direct_child(label, "idx")?.attribute("val")?.parse().ok()?;
            let flag = |name: &str| {
                direct_child(label, name)
                    .and_then(|node| node.attribute("val"))
                    .map(|value| value == "1" || value == "true")
            };
            let show_val = if flag("delete") == Some(true) {
                Some(false)
            } else {
                flag("showVal")
            };
            let layout =
                direct_child(label, "layout").and_then(|node| direct_child(node, "manualLayout"));
            let offset = |name: &str| {
                layout
                    .and_then(|node| direct_child(node, name))
                    .and_then(|node| node.attribute("val"))
                    .and_then(|value| value.parse::<f64>().ok())
                    .filter(|value| value.is_finite())
            };
            Some(PointLabel {
                index,
                show_val,
                offset_x: offset("x"),
                offset_y: offset("y"),
            })
        })
        .collect()
}

pub(crate) fn cache_format_code(node: Node<'_, '_>) -> Option<String> {
    node.descendants()
        .find(|child| child.has_tag_name("formatCode"))
        .and_then(|child| child.text())
        .map(ToOwned::to_owned)
}

/// `c:dPt` entries paired with their `c:idx` value.
pub(crate) fn data_points<'a>(series: Node<'a, 'a>) -> impl Iterator<Item = (u32, Node<'a, 'a>)> {
    series
        .children()
        .filter(|node| node.has_tag_name("dPt"))
        .filter_map(|point| {
            let index = direct_child(point, "idx")?
                .attribute("val")?
                .parse::<u32>()
                .ok()?;
            Some((index, point))
        })
}

pub(crate) fn formula_ref(node: Node<'_, '_>) -> Option<String> {
    node.descendants()
        .find(|child| child.has_tag_name("f"))
        .and_then(|child| child.text())
        .map(ToOwned::to_owned)
        .filter(|value| !value.is_empty())
}

pub(crate) fn cached_values(node: Node<'_, '_>) -> Vec<String> {
    // multiLvlStrCache: sweeping every c:pt would flatten L levels into one
    // L×N array. The first c:lvl is the innermost (detail) level per OOXML.
    let scope = node
        .descendants()
        .find(|child| child.has_tag_name("lvl"))
        .unwrap_or(node);
    scope
        .descendants()
        .filter(|child| child.has_tag_name("pt"))
        .filter_map(point_value)
        .collect()
}

pub(crate) fn point_value(point: Node<'_, '_>) -> Option<String> {
    point
        .children()
        .find(|child| child.has_tag_name("v"))
        .and_then(|value| value.text())
        .map(ToOwned::to_owned)
}

/// Caps idx expansion so a corrupt ptCount cannot balloon the arrays.
pub(crate) const MAX_CACHE_SLOTS: usize = 4096;

/// Slot count for idx-aligned expansion: max(ptCount, max idx + 1). None
/// (an idx-less point or an implausible width) falls back to document-order
/// compaction, the legacy behavior.
pub(crate) fn cache_slot_count(cache: Node<'_, '_>, points: &[Node<'_, '_>]) -> Option<usize> {
    let mut max_idx = 0usize;
    for point in points {
        max_idx = max_idx.max(numeric_attribute(*point, "idx")?);
    }
    let pt_count = cache
        .descendants()
        .find(|child| child.has_tag_name("ptCount"))
        .and_then(|count| numeric_attribute(count, "val"))
        .unwrap_or(0);
    let slots = pt_count.max(max_idx + 1);
    (slots <= MAX_CACHE_SLOTS).then_some(slots)
}

/// Cache points expanded onto their `c:pt/@idx` slots (None = blank cell).
/// Sparse category and value caches only stay aligned in idx space —
/// compacting each independently shifts later points left (#prod combo
/// charts whose tail rows are empty).
pub(crate) fn cached_points(node: Node<'_, '_>) -> Vec<Option<String>> {
    let scope = node
        .descendants()
        .find(|child| child.has_tag_name("lvl"))
        .unwrap_or(node);
    let points: Vec<Node<'_, '_>> = scope
        .descendants()
        .filter(|child| child.has_tag_name("pt"))
        .collect();
    if points.is_empty() {
        return Vec::new();
    }
    match cache_slot_count(node, &points) {
        Some(slots) => {
            let mut expanded: Vec<Option<String>> = vec![None; slots];
            for point in &points {
                if let Some(slot) =
                    numeric_attribute(*point, "idx").and_then(|index| expanded.get_mut(index))
                {
                    *slot = point_value(*point);
                }
            }
            expanded
        }
        None => points.iter().map(|point| point_value(*point)).collect(),
    }
}

/// First outer level of a multiLvlStrCache: each pt idx marks a group start
/// in cache-idx space; the span runs until the next pt (or ptCount). Spans
/// are remapped onto the positions `cached_points` emits — idx space when
/// the cache expands, document order otherwise — so sparse caches cannot
/// misalign groups against categories. Ambiguity — an outer pt without an
/// idx, or a group whose members are not contiguous in the emitted order —
/// skips the groups entirely.
pub(crate) fn category_groups(node: Node<'_, '_>) -> Option<Vec<CategoryGroup>> {
    let cache = node
        .descendants()
        .find(|child| child.has_tag_name("multiLvlStrCache"))?;
    let mut levels = cache.children().filter(|child| child.has_tag_name("lvl"));
    let inner = levels.next()?;
    let outer = levels.next()?;
    let inner_points: Vec<Node<'_, '_>> = inner
        .children()
        .filter(|child| child.has_tag_name("pt"))
        .collect();
    if inner_points.is_empty() {
        return None;
    }
    // Mirror cached_points: an expanded cache emits each pt at its idx
    // (blank slots included), a compacted one at its document-order position.
    let slot_count = cache_slot_count(node, &inner_points);
    let inner_idx: Vec<usize> = inner_points
        .iter()
        .enumerate()
        .map(|(position, point)| numeric_attribute(*point, "idx").unwrap_or(position))
        .collect();
    let outer_points: Vec<Node<'_, '_>> = outer
        .children()
        .filter(|child| child.has_tag_name("pt"))
        .collect();
    let mut starts: Vec<(usize, String)> = outer_points
        .iter()
        .filter_map(|point| {
            Some((
                numeric_attribute(*point, "idx")?,
                direct_child(*point, "v")?.text()?.to_owned(),
            ))
        })
        .collect();
    if starts.is_empty() || starts.len() != outer_points.len() {
        return None;
    }
    starts.sort_by_key(|(idx, _)| *idx);
    let point_count = direct_child(cache, "ptCount")
        .and_then(|count| numeric_attribute(count, "val"))
        .unwrap_or_else(|| inner_idx.iter().max().map_or(0, |max| max + 1));
    // A group's members are the emitted positions whose idx falls in
    // [start, next); document order need not be idx order, so require the
    // member positions to be contiguous before expressing them as a span.
    let mut groups = Vec::new();
    for (position, (idx, label)) in starts.iter().enumerate() {
        let next = starts
            .get(position + 1)
            .map_or_else(|| point_count.max(*idx), |(next_idx, _)| *next_idx);
        // Expanded caches carry blank slots too, so the span is the idx
        // range itself.
        if let Some(slots) = slot_count {
            let end = next.min(slots);
            if *idx < end {
                groups.push(CategoryGroup {
                    label: label.clone(),
                    start: *idx,
                    end,
                });
            }
            continue;
        }
        let members: Vec<usize> = inner_idx
            .iter()
            .enumerate()
            .filter(|(_, inner)| (*idx..next).contains(*inner))
            .map(|(emitted, _)| emitted)
            .collect();
        let (Some(&start), Some(&last)) = (members.first(), members.last()) else {
            continue;
        };
        let end = last + 1;
        if end - start != members.len() {
            return None;
        }
        groups.push(CategoryGroup {
            label: label.clone(),
            start,
            end,
        });
    }
    (!groups.is_empty()).then_some(groups)
}

pub(crate) fn first_cached_value(node: Node<'_, '_>) -> Option<String> {
    cached_values(node).into_iter().next().or_else(|| {
        node.descendants()
            .find(|child| child.has_tag_name("v"))
            .and_then(|child| child.text())
            .map(ToOwned::to_owned)
    })
}

pub(crate) fn marker_value(marker: Node<'_, '_>, name: &str) -> Option<usize> {
    marker
        .children()
        .find(|child| child.has_tag_name(name))
        .and_then(|child| child.text())
        .and_then(|value| value.parse::<usize>().ok())
}

pub(crate) fn marker_signed_value(marker: Node<'_, '_>, name: &str) -> Option<i64> {
    marker
        .children()
        .find(|child| child.has_tag_name(name))
        .and_then(|child| child.text())
        .and_then(|value| value.parse::<i64>().ok())
}

pub(crate) fn numeric_attribute(node: Node<'_, '_>, name: &str) -> Option<usize> {
    node.attribute(name)?.parse::<usize>().ok()
}

// ─── Full c:trendline & c:errBars Parsers ──────────────────────────────────

fn ct_bool(parent: Node<'_, '_>, tag: &str) -> bool {
    direct_child(parent, tag)
        .is_some_and(|node| !matches!(node.attribute("val"), Some("0") | Some("false")))
}

/// Parses a classic `<c:trendline>` element with full regression properties:
/// type (`linear`, `exp`, `log`, `poly`, `power`, `movingAvg`), polynomial
/// `order`, moving-average `period`, `dispRSqr`, `dispEq`, `forward`,
/// `backward`, and `intercept`.
pub(crate) fn parse_trendline_spec(series: Node<'_, '_>) -> Option<TrendlineSpec> {
    let node = direct_child(series, "trendline")
        .or_else(|| series.descendants().find(|n| n.has_tag_name("trendline")))?;
    let trendline_type = direct_child(node, "trendlineType")
        .and_then(|n| n.attribute("val"))
        .unwrap_or("linear")
        .to_owned();
    let order = direct_child(node, "order")
        .and_then(|n| n.attribute("val"))
        .and_then(|v| v.parse::<u32>().ok());
    let period = direct_child(node, "period")
        .and_then(|n| n.attribute("val"))
        .and_then(|v| v.parse::<u32>().ok());
    let disp_r_sqr = ct_bool(node, "dispRSqr");
    let disp_eq = ct_bool(node, "dispEq");
    let float_child = |tag: &str| {
        direct_child(node, tag)
            .and_then(|n| n.attribute("val"))
            .and_then(|v| v.parse::<f64>().ok())
            .filter(|v| v.is_finite())
    };
    Some(TrendlineSpec {
        trendline_type,
        order,
        period,
        disp_r_sqr,
        disp_eq,
        forward: float_child("forward"),
        backward: float_child("backward"),
        intercept: float_child("intercept"),
    })
}

/// Parses all `<c:errBars>` elements of a series (X and/or Y error bars).
pub(crate) fn parse_error_bars_specs(series: Node<'_, '_>) -> Vec<ErrorBarsSpec> {
    series
        .children()
        .filter(|node| node.has_tag_name("errBars"))
        .map(|node| {
            let dir = direct_child(node, "errDir")
                .and_then(|n| n.attribute("val"))
                .unwrap_or("y")
                .to_owned();
            let bar_type = direct_child(node, "errBarType")
                .and_then(|n| n.attribute("val"))
                .unwrap_or("both")
                .to_owned();
            let val_type = direct_child(node, "errValType")
                .and_then(|n| n.attribute("val"))
                .unwrap_or("fixedVal")
                .to_owned();
            let val = direct_child(node, "val")
                .and_then(|n| n.attribute("val"))
                .and_then(|v| v.parse::<f64>().ok())
                .filter(|v| v.is_finite());
            let no_end_cap = ct_bool(node, "noEndCap");
            let parse_custom = |tag: &str| -> Option<Vec<f64>> {
                let container = direct_child(node, tag)?;
                let nums: Vec<f64> = cached_points(container)
                    .into_iter()
                    .map(|p| {
                        p.as_deref()
                            .and_then(|v| v.trim().parse::<f64>().ok())
                            .filter(|v| v.is_finite())
                            .unwrap_or(0.0)
                    })
                    .collect();
                (!nums.is_empty()).then_some(nums)
            };
            let plus_values = if val_type == "cust" {
                parse_custom("plus")
            } else {
                None
            };
            let minus_values = if val_type == "cust" {
                parse_custom("minus")
            } else {
                None
            };
            ErrorBarsSpec {
                dir,
                bar_type,
                val_type,
                val,
                no_end_cap,
                plus_values,
                minus_values,
            }
        })
        .collect()
}

/// Encodes series analytics into `ChartSeries.trendline`:
/// - Plain string (`"linear"`, `"exp"`, etc.) when only a simple trendline
///   without extra options or error bars is present (backwards-compatible).
/// - Compact JSON envelope when extra trendline options (`order`, `period`,
///   `dispRSqr`, `dispEq`), `errBars`, `bubbleSizes`, or `subtotals` exist.
fn encode_series_analytics(
    trendline: Option<TrendlineSpec>,
    err_bars: Option<Vec<ErrorBarsSpec>>,
    bubble_sizes: Option<Vec<f64>>,
    subtotals: Option<Vec<usize>>,
) -> Option<String> {
    if err_bars.is_none() && bubble_sizes.is_none() && subtotals.is_none() {
        let spec = trendline?;
        let is_plain = spec.order.is_none()
            && spec.period.is_none()
            && !spec.disp_r_sqr
            && !spec.disp_eq
            && spec.forward.is_none()
            && spec.backward.is_none()
            && spec.intercept.is_none();
        if is_plain {
            return Some(spec.trendline_type);
        }
        let env = SeriesAnalyticsEnvelope {
            trendline: Some(spec),
            ..Default::default()
        };
        return serde_json::to_string(&env).ok();
    }
    let env = SeriesAnalyticsEnvelope {
        trendline,
        err_bars,
        bubble_sizes,
        subtotals,
    };
    serde_json::to_string(&env).ok()
}

// ─── Office 2016+ chartEx (`cx:chartSpace` / `cx:chart`) Parser ────────────

const CHART_EX_NS: &str = "http://schemas.microsoft.com/office/drawing/2014/chartex";

pub(crate) fn is_chart_ex(document: &Document<'_>) -> bool {
    let root = document.root_element();
    if root.tag_name().namespace() == Some(CHART_EX_NS) {
        return true;
    }
    document.descendants().any(|node| {
        node.is_element()
            && (node.has_tag_name("chartData")
                || node.has_tag_name("plotAreaRegion")
                || (node.has_tag_name("series") && node.attribute("layoutId").is_some()))
    })
}

struct ChartExDataBlock {
    categories: Vec<String>,
    category_groups: Option<Vec<CategoryGroup>>,
    categories_ref: Option<String>,
    values: Vec<f64>,
    blanks: Vec<usize>,
    values_ref: Option<String>,
    number_format: Option<String>,
}

fn parse_chart_ex_data_block(
    data_node: Node<'_, '_>,
    lookup: &mut SourceFormatLookup<'_>,
) -> ChartExDataBlock {
    let mut categories: Vec<String> = Vec::new();
    let mut category_groups: Option<Vec<CategoryGroup>> = None;
    let mut categories_ref: Option<String> = None;

    if let Some(str_dim) = direct_child(data_node, "strDim") {
        categories_ref = formula_ref(str_dim);
        let levels: Vec<Node<'_, '_>> = str_dim
            .children()
            .filter(|child| child.has_tag_name("lvl"))
            .collect();
        if let Some(inner_lvl) = levels.first() {
            let pts: Vec<Node<'_, '_>> = inner_lvl
                .children()
                .filter(|child| child.has_tag_name("pt"))
                .collect();
            let count = inner_lvl
                .attribute("ptCount")
                .and_then(|v| v.parse::<usize>().ok())
                .unwrap_or(pts.len())
                .min(MAX_CACHE_SLOTS);
            let mut expanded = vec![String::new(); count.max(pts.len())];
            for (pos, pt) in pts.iter().enumerate() {
                let idx = numeric_attribute(*pt, "idx").unwrap_or(pos);
                if idx < expanded.len() {
                    expanded[idx] = pt.text().unwrap_or_default().to_owned();
                }
            }
            categories = expanded;
        }
        // Second level of cx:strDim carries outer hierarchy groups (Treemap / Sunburst).
        if let Some(outer_lvl) = levels.get(1) {
            let mut starts: Vec<(usize, String)> = outer_lvl
                .children()
                .filter(|child| child.has_tag_name("pt"))
                .filter_map(|pt| {
                    let idx = numeric_attribute(pt, "idx")?;
                    let label = pt.text()?.trim().to_owned();
                    (!label.is_empty()).then_some((idx, label))
                })
                .collect();
            starts.sort_by_key(|(idx, _)| *idx);
            let total = categories.len();
            let mut groups = Vec::new();
            for (pos, (start, label)) in starts.iter().enumerate() {
                let end = starts
                    .get(pos + 1)
                    .map_or(total, |(next_idx, _)| (*next_idx).min(total));
                if *start < end {
                    groups.push(CategoryGroup {
                        label: label.clone(),
                        start: *start,
                        end,
                    });
                }
            }
            if !groups.is_empty() {
                category_groups = Some(groups);
            }
        }
    }

    let mut values: Vec<f64> = Vec::new();
    let mut blanks: Vec<usize> = Vec::new();
    let mut values_ref: Option<String> = None;
    let mut number_format: Option<String> = None;

    if let Some(num_dim) = direct_child(data_node, "numDim") {
        values_ref = formula_ref(num_dim);
        if let Some(lvl) = direct_child(num_dim, "lvl") {
            number_format = lvl
                .attribute("formatCode")
                .filter(|code| !code.is_empty() && *code != "General")
                .map(ToOwned::to_owned)
                .or_else(|| values_ref.as_deref().and_then(|r| lookup(r)));
            let pts: Vec<Node<'_, '_>> = lvl
                .children()
                .filter(|child| child.has_tag_name("pt"))
                .collect();
            let count = lvl
                .attribute("ptCount")
                .and_then(|v| v.parse::<usize>().ok())
                .unwrap_or(pts.len())
                .min(MAX_CACHE_SLOTS);
            let slots = count.max(pts.len());
            let mut raw_slots: Vec<Option<f64>> = vec![None; slots];
            for (pos, pt) in pts.iter().enumerate() {
                let idx = numeric_attribute(*pt, "idx").unwrap_or(pos);
                if idx < raw_slots.len() {
                    raw_slots[idx] = pt
                        .text()
                        .and_then(|v| v.trim().parse::<f64>().ok())
                        .filter(|v| v.is_finite());
                }
            }
            for (idx, slot) in raw_slots.into_iter().enumerate() {
                match slot {
                    Some(v) => values.push(v),
                    None => {
                        values.push(0.0);
                        blanks.push(idx);
                    }
                }
            }
        }
    }

    ChartExDataBlock {
        categories,
        category_groups,
        categories_ref,
        values,
        blanks,
        values_ref,
        number_format,
    }
}

/// Parses an Office 2016+ `xl/charts/chartEx*.xml` (`cx:chartSpace`) document
/// into `ChartMetadata` supporting `waterfall`, `treemap`, `sunburst`,
/// `histogram`, `boxWhisker`, `funnel`, `paretoLine`, and `regionMap`.
pub(crate) fn parse_chart_ex(
    document: &Document<'_>,
    colors: &ColorContext,
    lookup: &mut SourceFormatLookup<'_>,
) -> ChartMetadata {
    let mut data_blocks: HashMap<String, ChartExDataBlock> = HashMap::new();
    if let Some(chart_data) = document
        .descendants()
        .find(|node| node.has_tag_name("chartData"))
    {
        for data_node in chart_data
            .children()
            .filter(|node| node.has_tag_name("data"))
        {
            let id = data_node.attribute("id").unwrap_or("0").to_owned();
            data_blocks.insert(id, parse_chart_ex_data_block(data_node, lookup));
        }
    }

    let chart_node = document
        .descendants()
        .find(|node| node.has_tag_name("chart"));
    let title = chart_node
        .and_then(|chart| direct_child(chart, "title"))
        .map(|node| {
            let rich = node
                .descendants()
                .filter(|c| c.has_tag_name("t"))
                .filter_map(|c| c.text())
                .collect::<String>();
            if !rich.is_empty() {
                return rich;
            }
            node.descendants()
                .filter(|c| c.has_tag_name("v"))
                .filter_map(|c| c.text())
                .collect::<String>()
        })
        .unwrap_or_default();

    let legend = chart_node
        .and_then(|chart| direct_child(chart, "legend"))
        .map(|node| match node.attribute("pos") {
            Some("b") => "bottom",
            Some("t") => "top",
            Some("l") => "left",
            _ => "right",
        })
        .unwrap_or("none")
        .to_owned();

    let mut chart_types: Vec<String> = Vec::new();
    let mut series_list: Vec<ChartSeries> = Vec::new();
    let cx_series_nodes: Vec<Node<'_, '_>> = document
        .descendants()
        .filter(|node| node.has_tag_name("series") && node.attribute("layoutId").is_some())
        .collect();

    for (index, ser_node) in cx_series_nodes.iter().enumerate() {
        let raw_layout = ser_node.attribute("layoutId").unwrap_or("waterfall");
        let has_binning = ser_node
            .descendants()
            .any(|node| node.has_tag_name("binning"));
        let layout_id = if raw_layout == "clusteredColumn" && has_binning {
            "histogram"
        } else if CHART_EX_LAYOUT_IDS.contains(&raw_layout) {
            raw_layout
        } else {
            raw_layout
        };
        if !chart_types.iter().any(|existing| existing == layout_id) {
            chart_types.push(layout_id.to_owned());
        }

        let name = direct_child(*ser_node, "tx")
            .map(|tx| {
                let rich = tx
                    .descendants()
                    .filter(|c| c.has_tag_name("t"))
                    .filter_map(|c| c.text())
                    .collect::<String>();
                if !rich.is_empty() {
                    return rich;
                }
                tx.descendants()
                    .filter(|c| c.has_tag_name("v"))
                    .filter_map(|c| c.text())
                    .collect::<String>()
            })
            .filter(|value| !value.is_empty())
            .unwrap_or_else(|| format!("Series{}", index + 1));

        let data_id = direct_child(*ser_node, "dataId")
            .and_then(|node| node.attribute("val"))
            .unwrap_or("0");
        let block = data_blocks.get(data_id);

        let color = direct_child(*ser_node, "spPr")
            .and_then(|sppr| drawing_fill_color(sppr, colors))
            .or_else(|| theme_accent(colors, index % 6 + 1).map(|base| tint_to_hex(base, 0.0)));

        // Waterfall subtotal point indices (`cx:layoutPr/cx:subtotals/cx:idx/@val`).
        let subtotals: Vec<usize> = ser_node
            .descendants()
            .filter(|n| n.has_tag_name("subtotals"))
            .flat_map(|sub| {
                sub.children()
                    .filter(|c| c.has_tag_name("idx"))
                    .filter_map(|c| numeric_attribute(c, "val"))
            })
            .collect();

        let data_labels = direct_child(*ser_node, "dLbls").map(|lbls| {
            let vis = direct_child(lbls, "visibility");
            let show_val = vis
                .and_then(|v| v.attribute("value"))
                .is_some_and(|v| v == "1" || v == "true");
            let show_cat = vis
                .and_then(|v| v.attribute("categoryName"))
                .is_some_and(|v| v == "1" || v == "true");
            if show_val {
                "value".to_owned()
            } else if show_cat {
                "category-percent".to_owned()
            } else {
                "none".to_owned()
            }
        });

        let trendline = encode_series_analytics(
            None,
            None,
            None,
            (!subtotals.is_empty()).then_some(subtotals),
        );

        series_list.push(ChartSeries {
            name,
            name_ref: None,
            categories: block.map(|b| b.categories.clone()).unwrap_or_default(),
            values: block.map(|b| b.values.clone()).unwrap_or_default(),
            blanks: block.and_then(|b| (!b.blanks.is_empty()).then(|| b.blanks.clone())),
            number_format: block.and_then(|b| b.number_format.clone()),
            category_format: None,
            color,
            trendline,
            values_ref: block.and_then(|b| b.values_ref.clone()),
            categories_ref: block.and_then(|b| b.categories_ref.clone()),
            point_colors: None,
            explosion_pct: None,
            point_explosions: None,
            line_color: None,
            line_width: None,
            smooth: None,
            marker: None,
            category_groups: block.and_then(|b| b.category_groups.clone()),
            plot: Some(layout_id.to_owned()),
            data_labels,
            point_labels: None,
        });
    }

    let chart_data_labels = series_list.first().and_then(|s| s.data_labels.clone());
    let mut x_axis: Option<AxisInfo> = None;
    let mut y_axis: Option<AxisInfo> = None;
    for axis_node in document
        .descendants()
        .filter(|node| node.has_tag_name("axis"))
    {
        let is_val = direct_child(axis_node, "valScaling").is_some();
        let scaling = direct_child(axis_node, "valScaling");
        let min = scaling
            .and_then(|s| s.attribute("min"))
            .and_then(|v| v.parse::<f64>().ok())
            .filter(|v| v.is_finite());
        let max = scaling
            .and_then(|s| s.attribute("max"))
            .and_then(|v| v.parse::<f64>().ok())
            .filter(|v| v.is_finite());
        let axis_title = direct_child(axis_node, "title")
            .map(|t| {
                t.descendants()
                    .filter(|c| c.has_tag_name("t") || c.has_tag_name("v"))
                    .filter_map(|c| c.text())
                    .collect::<String>()
            })
            .filter(|t| !t.is_empty());
        let info = AxisInfo {
            title: axis_title,
            min,
            max,
            major_unit: scaling
                .and_then(|s| s.attribute("majorUnit"))
                .and_then(|v| v.parse::<f64>().ok())
                .filter(|v| v.is_finite()),
            num_fmt: direct_child(axis_node, "numFmt")
                .and_then(|n| n.attribute("formatCode"))
                .filter(|c| !c.is_empty() && *c != "General")
                .map(ToOwned::to_owned),
            major_gridlines: direct_child(axis_node, "majorGridlines").is_some(),
            hidden: axis_node
                .attribute("hidden")
                .is_some_and(|v| v == "1" || v == "true"),
            reversed: false,
            position: Some(if is_val { "l" } else { "b" }.to_owned()),
            label_size: None,
            label_color: None,
            title_size: None,
            title_color: None,
            display_unit: None,
            display_unit_label: None,
        };
        if is_val {
            if y_axis.is_none() {
                y_axis = Some(info);
            }
        } else if x_axis.is_none() {
            x_axis = Some(info);
        }
    }

    ChartMetadata {
        chart_types,
        bar_direction: None,
        title,
        legend,
        data_labels: chart_data_labels,
        data_label_position: None,
        data_label_format: None,
        axis_titles: None,
        grouping: None,
        gridlines: y_axis.as_ref().map(|axis| axis.major_gridlines),
        value_axis: y_axis
            .as_ref()
            .filter(|a| a.min.is_some() || a.max.is_some())
            .map(|a| ValueAxisBounds {
                min: a.min,
                max: a.max,
            }),
        category_axis_format: x_axis.as_ref().and_then(|a| a.num_fmt.clone()),
        gap_width_pct: None,
        hole_size_pct: None,
        x_axis,
        y_axis,
        scatter_style: None,
        line_markers: None,
        secondary_y_axis: None,
        disp_blanks_as: None,
        title_style: None,
        chart_area_fill: None,
        plot_area_fill: None,
        data_label_style: None,
        series: series_list,
    }
}

#[cfg(test)]
mod p2_05_tests {
    use super::*;

    fn parse_meta(xml: &str) -> ChartMetadata {
        let doc = roxmltree::Document::parse(xml).expect("valid xml");
        let colors = ColorContext::default();
        chart_metadata(&doc, &colors, &mut |_| None)
    }

    #[test]
    fn parses_classic_bubble_stock_and_surface_charts() {
        let bubble = parse_meta(
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
              <c:chart><c:plotArea><c:bubbleChart>
                <c:ser>
                  <c:xVal><c:numCache><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt></c:numCache></c:xVal>
                  <c:yVal><c:numCache><c:pt idx="0"><c:v>5</c:v></c:pt><c:pt idx="1"><c:v>15</c:v></c:pt></c:numCache></c:yVal>
                  <c:bubbleSize><c:numCache><c:pt idx="0"><c:v>4</c:v></c:pt><c:pt idx="1"><c:v>9</c:v></c:pt></c:numCache></c:bubbleSize>
                </c:ser>
              </c:bubbleChart></c:plotArea></c:chart>
            </c:chartSpace>"#,
        );
        assert_eq!(bubble.chart_types, vec!["bubbleChart"]);
        assert_eq!(bubble.series[0].values, vec![5.0, 15.0]);
        assert!(
            bubble.series[0]
                .trendline
                .as_deref()
                .unwrap_or("")
                .contains("\"bubbleSizes\":[4.0,9.0]")
        );

        let stock = parse_meta(
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
              <c:chart><c:plotArea><c:stockChart><c:ser/></c:stockChart></c:plotArea></c:chart>
            </c:chartSpace>"#,
        );
        assert_eq!(stock.chart_types, vec!["stockChart"]);

        let surface = parse_meta(
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
              <c:chart><c:plotArea><c:surfaceChart><c:ser/></c:surfaceChart></c:plotArea></c:chart>
            </c:chartSpace>"#,
        );
        assert_eq!(surface.chart_types, vec!["surfaceChart"]);
    }

    #[test]
    fn parses_trendline_options_and_error_bars() {
        let xml = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
          <c:chart><c:plotArea><c:scatterChart>
            <c:ser>
              <c:xVal><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:xVal>
              <c:yVal><c:numCache><c:pt idx="0"><c:v>2</c:v></c:pt><c:pt idx="1"><c:v>4</c:v></c:pt></c:numCache></c:yVal>
              <c:trendline>
                <c:trendlineType val="poly"/>
                <c:order val="3"/>
                <c:dispRSqr val="1"/>
                <c:dispEq val="1"/>
              </c:trendline>
              <c:errBars>
                <c:errDir val="y"/>
                <c:errBarType val="both"/>
                <c:errValType val="percentage"/>
                <c:val val="10"/>
              </c:errBars>
              <c:errBars>
                <c:errDir val="x"/>
                <c:errBarType val="plus"/>
                <c:errValType val="fixedVal"/>
                <c:val val="0.5"/>
                <c:noEndCap val="1"/>
              </c:errBars>
            </c:ser>
          </c:scatterChart></c:plotArea></c:chart>
        </c:chartSpace>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let ser = doc.descendants().find(|n| n.has_tag_name("ser")).unwrap();
        let tl = parse_trendline_spec(ser).expect("trendline parsed");
        assert_eq!(tl.trendline_type, "poly");
        assert_eq!(tl.order, Some(3));
        assert!(tl.disp_r_sqr);
        assert!(tl.disp_eq);

        let eb = parse_error_bars_specs(ser);
        assert_eq!(eb.len(), 2);
        assert_eq!(eb[0].dir, "y");
        assert_eq!(eb[0].bar_type, "both");
        assert_eq!(eb[0].val_type, "percentage");
        assert_eq!(eb[0].val, Some(10.0));
        assert_eq!(eb[1].dir, "x");
        assert_eq!(eb[1].bar_type, "plus");
        assert_eq!(eb[1].val_type, "fixedVal");
        assert_eq!(eb[1].val, Some(0.5));
        assert!(eb[1].no_end_cap);

        let meta = parse_meta(xml);
        let encoded = meta.series[0].trendline.as_deref().unwrap();
        let json: serde_json::Value = serde_json::from_str(encoded).unwrap();
        assert_eq!(json["trendline"]["type"], "poly");
        assert_eq!(json["trendline"]["order"], 3);
        assert_eq!(json["trendline"]["dispRSqr"], true);
        assert_eq!(json["trendline"]["dispEq"], true);
        assert_eq!(json["errBars"][0]["valType"], "percentage");
    }

    #[test]
    fn preserves_plain_linear_trendline_string() {
        let meta = parse_meta(
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
              <c:chart><c:plotArea><c:lineChart>
                <c:ser><c:trendline><c:trendlineType val="linear"/></c:trendline></c:ser>
              </c:lineChart></c:plotArea></c:chart>
            </c:chartSpace>"#,
        );
        assert_eq!(meta.series[0].trendline.as_deref(), Some("linear"));
    }

    #[test]
    fn parses_chart_ex_waterfall_treemap_sunburst_histogram_boxwhisker_funnel() {
        let waterfall_xml = r#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">
          <cx:chartData>
            <cx:data id="0">
              <cx:strDim type="cat"><cx:lvl ptCount="3"><cx:pt idx="0">Start</cx:pt><cx:pt idx="1">Delta</cx:pt><cx:pt idx="2">Total</cx:pt></cx:lvl></cx:strDim>
              <cx:numDim type="val"><cx:lvl ptCount="3"><cx:pt idx="0">100</cx:pt><cx:pt idx="1">-25</cx:pt><cx:pt idx="2">75</cx:pt></cx:lvl></cx:numDim>
            </cx:data>
          </cx:chartData>
          <cx:chart>
            <cx:title><cx:tx><cx:txData><cx:v>Cash Bridge</cx:v></cx:txData></cx:tx></cx:title>
            <cx:plotArea><cx:plotAreaRegion>
              <cx:series layoutId="waterfall">
                <cx:tx><cx:txData><cx:v>Cash</cx:v></cx:txData></cx:tx>
                <cx:dataId val="0"/>
                <cx:layoutPr><cx:subtotals><cx:idx val="2"/></cx:subtotals></cx:layoutPr>
              </cx:series>
            </cx:plotAreaRegion></cx:plotArea>
            <cx:legend pos="b"/>
          </cx:chart>
        </cx:chartSpace>"#;
        let wf = parse_meta(waterfall_xml);
        assert_eq!(wf.chart_types, vec!["waterfall"]);
        assert_eq!(wf.title, "Cash Bridge");
        assert_eq!(wf.legend, "bottom");
        assert_eq!(wf.series[0].categories, vec!["Start", "Delta", "Total"]);
        assert_eq!(wf.series[0].values, vec![100.0, -25.0, 75.0]);
        assert!(
            wf.series[0]
                .trendline
                .as_deref()
                .unwrap_or("")
                .contains("\"subtotals\":[2]")
        );

        let treemap_xml = r#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">
          <cx:chartData>
            <cx:data id="0">
              <cx:strDim type="cat">
                <cx:lvl ptCount="3"><cx:pt idx="0">A</cx:pt><cx:pt idx="1">B</cx:pt><cx:pt idx="2">C</cx:pt></cx:lvl>
                <cx:lvl ptCount="3"><cx:pt idx="0">North</cx:pt><cx:pt idx="2">South</cx:pt></cx:lvl>
              </cx:strDim>
              <cx:numDim type="val"><cx:lvl ptCount="3"><cx:pt idx="0">40</cx:pt><cx:pt idx="1">30</cx:pt><cx:pt idx="2">50</cx:pt></cx:lvl></cx:numDim>
            </cx:data>
          </cx:chartData>
          <cx:chart><cx:plotArea><cx:plotAreaRegion>
            <cx:series layoutId="treemap"><cx:dataId val="0"/></cx:series>
          </cx:plotAreaRegion></cx:plotArea></cx:chart>
        </cx:chartSpace>"#;
        let tm = parse_meta(treemap_xml);
        assert_eq!(tm.chart_types, vec!["treemap"]);
        let groups = tm.series[0].category_groups.as_ref().expect("groups");
        assert_eq!(groups.len(), 2);
        assert_eq!(groups[0].label, "North");
        assert_eq!((groups[0].start, groups[0].end), (0, 2));
        assert_eq!(groups[1].label, "South");
        assert_eq!((groups[1].start, groups[1].end), (2, 3));

        for layout in ["sunburst", "histogram", "boxWhisker", "funnel"] {
            let xml = format!(
                r#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">
                  <cx:chartData><cx:data id="0"><cx:numDim type="val"><cx:lvl ptCount="2"><cx:pt idx="0">10</cx:pt><cx:pt idx="1">20</cx:pt></cx:lvl></cx:numDim></cx:data></cx:chartData>
                  <cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="{layout}"><cx:dataId val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart>
                </cx:chartSpace>"#
            );
            let parsed = parse_meta(&xml);
            assert_eq!(parsed.chart_types, vec![layout]);
            assert_eq!(parsed.series[0].values, vec![10.0, 20.0]);
        }
    }
}
