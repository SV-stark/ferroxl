//! Reading drawings, charts, and embedded images from worksheet relationships.

use std::collections::HashMap;
use std::io::{Cursor, Read};

use zip::ZipArchive;

use crate::cell::utils::{column_index_from_string, coordinate_from_string};
use crate::charts::reference::ReferenceDataType;
use crate::charts::{Chart, Reference, Series};
use crate::drawing::{read_png_dimensions, AnchorType, Image};
use crate::units::emu_to_pixels;
use crate::worksheet::Worksheet;
use crate::xml::constants::PACKAGE_WORKSHEET_RELS;
use crate::xml::functions::{fromstring, Element};

const DRAWING_REL_SUFFIX: &str = "/drawing";
const CHART_REL_SUFFIX: &str = "/chart";
const IMAGE_REL_SUFFIX: &str = "/image";

/// Read all drawings (images and charts) attached to `worksheet_part` and populate
/// `worksheet.images` and `worksheet.charts`.
pub fn read_drawings_for_sheet(
    archive: &mut ZipArchive<Cursor<Vec<u8>>>,
    names: &[String],
    worksheet_part: &str,
    worksheet: &mut Worksheet,
) {
    let Some(codename) = worksheet_part.rsplit('/').next() else {
        return;
    };
    let rels_part = format!("{PACKAGE_WORKSHEET_RELS}/{codename}.rels");
    let Some(rels_data) = read_part(archive, &rels_part) else {
        return;
    };
    let Ok(rels_root) = fromstring(&rels_data) else {
        return;
    };

    let mut drawing_parts = Vec::new();
    for rel in find_all_descendants(&rels_root, "Relationship") {
        let Some(rel_type) = rel.get("Type") else {
            continue;
        };
        if !rel_type.ends_with(DRAWING_REL_SUFFIX) {
            continue;
        }
        let Some(target) = rel.get("Target") else {
            continue;
        };
        let resolved = resolve_target(worksheet_part, target);
        if names.iter().any(|n| n == &resolved) {
            drawing_parts.push(resolved);
        }
    }

    for drawing_part in drawing_parts {
        let Some(drawing_xml) = read_part(archive, &drawing_part) else {
            continue;
        };
        let Ok(drawing_root) = fromstring(&drawing_xml) else {
            continue;
        };

        // Load drawing relationships mapping rId -> (rel_type, resolved_path).
        let drawing_rels = load_drawing_rels(archive, &drawing_part);

        for anchor_name in ["twoCellAnchor", "oneCellAnchor", "absoluteAnchor"] {
            for anchor in find_all_descendants(&drawing_root, anchor_name) {
                let (anchor_col, anchor_row) = read_anchor_from(anchor);
                let (width_px, height_px) = read_ext_size(anchor);
                let anchor_type = if anchor_name == "oneCellAnchor" {
                    AnchorType::OneCell
                } else {
                    AnchorType::Absolute
                };

                // Embedded image (<xdr:pic> -> <a:blip r:embed="rIdX"/>)
                if let Some(blip) = find_descendant(anchor, "blip") {
                    if let Some(rid) = attr_by_local(blip, "embed") {
                        if let Some((rel_type, media_path)) = drawing_rels.get(rid) {
                            if rel_type.ends_with(IMAGE_REL_SUFFIX)
                                && names.iter().any(|n| n == media_path)
                            {
                                if let Some(data) = read_part(archive, media_path) {
                                    let ext = media_path
                                        .rsplit('.')
                                        .next()
                                        .unwrap_or("png")
                                        .to_ascii_lowercase();
                                    let dims = if ext == "png" {
                                        read_png_dimensions(&data).unwrap_or((
                                            width_px.max(0) as u32,
                                            height_px.max(0) as u32,
                                        ))
                                    } else {
                                        (width_px.max(0) as u32, height_px.max(0) as u32)
                                    };
                                    let mut img = Image::new(data, &ext, dims);
                                    img.drawing.anchor_type = anchor_type;
                                    img.drawing.anchor_col = anchor_col;
                                    img.drawing.anchor_row = anchor_row;
                                    if width_px > 0 {
                                        img.drawing.set_width(width_px);
                                    }
                                    if height_px > 0 {
                                        img.drawing.set_height(height_px);
                                    }
                                    worksheet.images.push(img);
                                }
                            }
                        }
                    }
                }

                // Embedded chart (<c:chart r:id="rIdX"/>)
                if let Some(chart_el) = find_descendant(anchor, "chart") {
                    if let Some(rid) = attr_by_local(chart_el, "id") {
                        if let Some((rel_type, chart_path)) = drawing_rels.get(rid) {
                            if rel_type.ends_with(CHART_REL_SUFFIX)
                                && names.iter().any(|n| n == chart_path)
                            {
                                if let Some(chart_xml) = read_part(archive, chart_path) {
                                    if let Some(mut chart) = parse_chart(&chart_xml) {
                                        chart.drawing.anchor_type = anchor_type;
                                        chart.drawing.anchor_col = anchor_col;
                                        chart.drawing.anchor_row = anchor_row;
                                        if width_px > 0 {
                                            chart.drawing.set_width(width_px);
                                        }
                                        if height_px > 0 {
                                            chart.drawing.set_height(height_px);
                                        }
                                        worksheet.charts.push(chart);
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }
    }
    worksheet.loaded_charts_count = worksheet.charts.len();
    worksheet.loaded_images_count = worksheet.images.len();
}

/// Parse chart XML into a [`Chart`] capturing type, title, and data series references.
pub fn parse_chart(xml: &[u8]) -> Option<Chart> {
    let root = fromstring(xml).ok()?;
    let mut chart = Chart::new();

    // Title text: concatenate all `<a:t>` (or `<c:v>`) inside `<c:title>`.
    if let Some(title_el) = find_descendant(&root, "title") {
        let mut parts = Vec::new();
        for t in find_all_descendants(title_el, "t") {
            if let Some(ref txt) = t.text {
                if !txt.is_empty() {
                    parts.push(txt.as_str());
                }
            }
        }
        if parts.is_empty() {
            for v in find_all_descendants(title_el, "v") {
                if let Some(ref txt) = v.text {
                    if !txt.is_empty() {
                        parts.push(txt.as_str());
                    }
                }
            }
        }
        if !parts.is_empty() {
            chart.title = parts.join("");
        }
    }

    // Identify the plot sub-chart element and extract series.
    let chart_types: &[&str] = &[
        "barChart",
        "bar3DChart",
        "lineChart",
        "line3DChart",
        "pieChart",
        "pie3DChart",
        "areaChart",
        "area3DChart",
        "scatterChart",
        "doughnutChart",
        "bubbleChart",
        "radarChart",
        "stockChart",
        "surfaceChart",
        "surface3DChart",
        "ofPieChart",
    ];
    for &ct in chart_types {
        if let Some(sub) = find_descendant(&root, ct) {
            chart.chart_type = ct;
            for ser_el in find_all_descendants(sub, "ser") {
                let val_ref = find_descendant(ser_el, "val")
                    .or_else(|| find_descendant(ser_el, "yVal"))
                    .and_then(|v| find_descendant(v, "f"))
                    .and_then(|f| f.text.as_deref())
                    .and_then(|t| parse_formula_ref(t, ReferenceDataType::Numeric))
                    .unwrap_or_else(|| {
                        Reference::new(
                            "",
                            (0, 0),
                            Some((0, 0)),
                            Some(ReferenceDataType::Numeric),
                            None,
                        )
                        .expect("empty numeric reference")
                    });
                let mut series = Series::new(val_ref);
                if let Some(tx_el) = find_descendant(ser_el, "tx") {
                    if let Some(v) = find_descendant(tx_el, "v") {
                        if let Some(ref txt) = v.text {
                            if !txt.is_empty() {
                                series.title = Some(txt.clone());
                            }
                        }
                    }
                }
                if let Some(cat_el) =
                    find_descendant(ser_el, "cat").or_else(|| find_descendant(ser_el, "xVal"))
                {
                    if let Some(f) = find_descendant(cat_el, "f") {
                        if let Some(ref txt) = f.text {
                            if let Some(cat_ref) = parse_formula_ref(txt, ReferenceDataType::String)
                            {
                                series = series.with_labels(cat_ref);
                            }
                        }
                    }
                }
                chart.series.push(series);
            }
            break;
        }
    }

    Some(chart)
}

fn parse_formula_ref(formula: &str, data_type: ReferenceDataType) -> Option<Reference> {
    let trimmed = formula.trim();
    let (sheet_raw, range_raw) = trimmed.split_once('!')?;
    let sheet_title = sheet_raw.trim().trim_matches('\'').replace("''", "'");
    let cleaned = range_raw.replace('$', "");
    let (start_s, end_s) = cleaned.split_once(':').unwrap_or((&cleaned, &cleaned));
    let (sc_l, sr) = coordinate_from_string(start_s).ok()?;
    let (ec_l, er) = coordinate_from_string(end_s).ok()?;
    let sc = column_index_from_string(&sc_l).ok()?;
    let ec = column_index_from_string(&ec_l).ok()?;
    let pos1 = (sr.saturating_sub(1) as usize, sc.saturating_sub(1) as usize);
    let pos2 = (er.saturating_sub(1) as usize, ec.saturating_sub(1) as usize);
    Reference::new(&sheet_title, pos1, Some(pos2), Some(data_type), None).ok()
}

fn load_drawing_rels(
    archive: &mut ZipArchive<Cursor<Vec<u8>>>,
    drawing_part: &str,
) -> HashMap<String, (String, String)> {
    let mut map = HashMap::new();
    let Some((dir, file)) = drawing_part.rsplit_once('/') else {
        return map;
    };
    let rels_path = format!("{dir}/_rels/{file}.rels");
    let Some(data) = read_part(archive, &rels_path) else {
        return map;
    };
    let Ok(root) = fromstring(&data) else {
        return map;
    };
    for rel in find_all_descendants(&root, "Relationship") {
        let (Some(id), Some(rel_type), Some(target)) =
            (rel.get("Id"), rel.get("Type"), rel.get("Target"))
        else {
            continue;
        };
        let resolved = resolve_target(drawing_part, target);
        map.insert(id.to_string(), (rel_type.to_string(), resolved));
    }
    map
}

fn read_anchor_from(anchor: &Element) -> (Option<i64>, Option<i64>) {
    let Some(from_el) = find_descendant(anchor, "from") else {
        return (None, None);
    };
    let col = find_descendant(from_el, "col")
        .and_then(|e| e.text.as_deref())
        .and_then(|t| t.trim().parse::<i64>().ok());
    let row = find_descendant(from_el, "row")
        .and_then(|e| e.text.as_deref())
        .and_then(|t| t.trim().parse::<i64>().ok());
    (col, row)
}

fn read_ext_size(anchor: &Element) -> (i64, i64) {
    let Some(ext) = find_descendant(anchor, "ext") else {
        return (0, 0);
    };
    let cx = ext
        .get("cx")
        .and_then(|v| v.parse::<i64>().ok())
        .map(emu_to_pixels)
        .unwrap_or(0);
    let cy = ext
        .get("cy")
        .and_then(|v| v.parse::<i64>().ok())
        .map(emu_to_pixels)
        .unwrap_or(0);
    (cx, cy)
}

fn tag_local(el: &Element) -> &str {
    let raw = el.tag.as_str();
    let after_brace = raw.rsplit('}').next().unwrap_or(raw);
    after_brace.rsplit(':').next().unwrap_or(after_brace)
}

fn find_descendant<'a>(el: &'a Element, local_name: &str) -> Option<&'a Element> {
    for child in &el.children {
        if tag_local(child) == local_name {
            return Some(child);
        }
        if let Some(found) = find_descendant(child, local_name) {
            return Some(found);
        }
    }
    None
}

fn find_all_descendants<'a>(el: &'a Element, local_name: &str) -> Vec<&'a Element> {
    let mut out = Vec::new();
    for child in &el.children {
        if tag_local(child) == local_name {
            out.push(child);
        }
        out.extend(find_all_descendants(child, local_name));
    }
    out
}

fn attr_by_local<'a>(el: &'a Element, local_name: &str) -> Option<&'a str> {
    el.attributes.iter().find_map(|(k, v)| {
        let after_brace = k.rsplit('}').next().unwrap_or(k);
        let local = after_brace.rsplit(':').next().unwrap_or(after_brace);
        if local == local_name {
            Some(v.as_str())
        } else {
            None
        }
    })
}

fn resolve_target(base_part: &str, target: &str) -> String {
    let clean_target = target.split(['?', '#']).next().unwrap_or(target);
    if let Some(abs) = clean_target.strip_prefix('/') {
        return normalise_part_path(abs);
    }
    let dir = base_part.rsplit_once('/').map(|(d, _)| d).unwrap_or("");
    let joined = if dir.is_empty() {
        clean_target.to_string()
    } else {
        format!("{dir}/{clean_target}")
    };
    normalise_part_path(&joined)
}

fn normalise_part_path(path: &str) -> String {
    let mut parts: Vec<&str> = Vec::new();
    for seg in path.split('/') {
        match seg {
            "" | "." => {}
            ".." => {
                parts.pop();
            }
            other => parts.push(other),
        }
    }
    parts.join("/")
}

fn read_part(archive: &mut ZipArchive<Cursor<Vec<u8>>>, name: &str) -> Option<Vec<u8>> {
    let mut entry = archive.by_name(name).ok()?;
    let mut data = Vec::with_capacity(entry.size() as usize);
    entry.read_to_end(&mut data).ok()?;
    Some(data)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn parses_bar_chart_title_and_series() {
        let xml = br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
            <c:chart>
                <c:title><c:tx><c:rich><a:p><a:r><a:t>Q1 Sales</a:t></a:r></a:p></c:rich></c:tx></c:title>
                <c:plotArea>
                    <c:barChart>
                        <c:ser>
                            <c:tx><c:v>Revenue</c:v></c:tx>
                            <c:cat><c:strRef><c:f>Sheet1!$A$2:$A$5</c:f></c:strRef></c:cat>
                            <c:val><c:numRef><c:f>Sheet1!$B$2:$B$5</c:f></c:numRef></c:val>
                        </c:ser>
                    </c:barChart>
                </c:plotArea>
            </c:chart>
        </c:chartSpace>"#;
        let chart = parse_chart(xml).expect("chart parsed");
        assert_eq!(chart.chart_type, "barChart");
        assert_eq!(chart.title, "Q1 Sales");
        assert_eq!(chart.series.len(), 1);
        assert_eq!(chart.series[0].title.as_deref(), Some("Revenue"));
    }

    #[test]
    fn resolves_relative_drawing_targets() {
        assert_eq!(
            resolve_target("xl/worksheets/sheet1.xml", "../drawings/drawing1.xml"),
            "xl/drawings/drawing1.xml"
        );
        assert_eq!(
            resolve_target("xl/drawings/drawing1.xml", "../media/image1.png"),
            "xl/media/image1.png"
        );
        assert_eq!(
            resolve_target("xl/worksheets/sheet1.xml", "/xl/charts/chart1.xml"),
            "xl/charts/chart1.xml"
        );
    }
}
