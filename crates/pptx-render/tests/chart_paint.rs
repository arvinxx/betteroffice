use ooxml_drawingml::GeometryPathCommand;
use pptx_edit::DeckSession;
use pptx_render::{Paint, Primitive, SlideRenderer};

const FIXTURE: &[u8] = include_bytes!("fixtures/chart-paint.pptx");
const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

fn chart(index: usize) -> Vec<Primitive> {
    let session = DeckSession::open(FIXTURE, 352).unwrap();
    let mut renderer = SlideRenderer::new();
    for bold in [false, true] {
        renderer.register_font("Arial", bold, false, FONT).unwrap();
    }
    renderer
        .layout_slide(session.package(), &session.snapshot().unwrap(), index)
        .unwrap()
        .display_list
        .primitives
        .iter()
        .find_map(|primitive| match primitive {
            Primitive::Chart { primitives, .. } => Some(primitives.clone()),
            _ => None,
        })
        .unwrap()
}

/// `(x, y, w, h, width)` of every straight line stroked in `color`.
fn lines(primitives: &[Primitive], color: &str) -> Vec<(f32, f32, f32, f32, f32)> {
    primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::Shape {
                geometry,
                x,
                y,
                w,
                h,
                stroke: Some(stroke),
                ..
            } if geometry == "line" && stroke.color == color => {
                Some((*x, *y, *w, *h, stroke.width))
            }
            _ => None,
        })
        .collect()
}

/// The number of cubic segments in each path stroked in `color`.
fn curves(primitives: &[Primitive], color: &str) -> Vec<usize> {
    primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::Shape {
                path,
                stroke: Some(stroke),
                ..
            } if stroke.color == color => Some(
                path.iter()
                    .filter(|command| matches!(command, GeometryPathCommand::Cubic { .. }))
                    .count(),
            ),
            _ => None,
        })
        .collect()
}

/// `(fill, outline)` of every filled shape no larger than a marker.
fn markers(primitives: &[Primitive]) -> Vec<(&str, Option<&str>)> {
    primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::Shape {
                w,
                h,
                fill: Some(Paint::Solid { color }),
                stroke,
                ..
            } if *w < 20.0 && *h < 20.0 => Some((
                color.as_str(),
                stroke.as_ref().map(|stroke| stroke.color.as_str()),
            )),
            _ => None,
        })
        .collect()
}

/// `(text, color, size, y)` of every text drawn.
fn texts(primitives: &[Primitive]) -> Vec<(&str, &str, f32, f32)> {
    primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::TextBox { paragraphs, y, .. } => {
                let run = &paragraphs[0].runs[0];
                Some((run.text.as_str(), run.color.as_str(), run.font_size_pt, *y))
            }
            _ => None,
        })
        .collect()
}

#[test]
fn a_scatter_strokes_its_gridlines_and_axes_as_their_sp_pr_says() {
    let chart = chart(0);
    let horizontal = lines(&chart, "#123456");
    assert_eq!(horizontal.len(), 4, "{horizontal:?}");
    assert!(horizontal.iter().all(|line| line.3 == 0.0 && line.4 == 2.0));
    let vertical = lines(&chart, "#7F8C8D40");
    assert_eq!(vertical.len(), 4, "{vertical:?}");
    assert!(vertical.iter().all(|line| line.2 == 0.0 && line.4 == 1.0));
    assert!(lines(&chart, "#D9D9D9").is_empty());

    assert_eq!(lines(&chart, "#C2185B").len(), 1);
    let x_axis = lines(&chart, "#16A085");
    assert_eq!(x_axis.len(), 5, "the axis and a tick mark per label");
    assert!(x_axis.iter().all(|line| (line.4 - 8.0 / 3.0).abs() < 0.001));
}

#[test]
fn a_scatter_paints_each_marker_from_its_own_sp_pr() {
    let chart = chart(0);
    let markers = markers(&chart);
    let count = |want| markers.iter().filter(|marker| **marker == want).count();
    assert_eq!(count(("#F2B63D", None)), 4, "{markers:?}");
    assert_eq!(count(("#8E44AD", Some("#2C3E50"))), 1, "{markers:?}");
    assert_eq!(count(("#FFFFFF00", Some("#E67E22"))), 5, "{markers:?}");
}

#[test]
fn a_custom_label_replaces_the_value_and_keeps_its_run_style() {
    let chart = chart(0);
    let texts = texts(&chart);
    let mut read: Vec<&str> = texts.iter().map(|text| text.0).collect();
    read.sort_unstable();
    assert_eq!(
        read,
        [
            "0", "0", "2", "3", "4", "6", "6", "9", "Cost", "Score", "Target"
        ],
        "axis labels, titles and the one custom label"
    );
    let style = |want: &str| {
        let text = texts.iter().find(|text| text.0 == want).unwrap();
        (text.1, text.2.round())
    };
    assert_eq!(style("Target"), ("#C0392B", 14.0));
    assert_eq!(style("Cost"), ("#2980B9", 12.0));
    assert_eq!(style("Score"), ("#D35400", 12.0));
    assert_eq!(style("9"), ("#5A6B7C", 10.0));
    assert_eq!(style("4"), ("#5A6B7C", 10.0));
}

#[test]
fn a_smooth_series_is_one_curve_and_the_others_stay_straight() {
    for index in [0, 1] {
        let chart = chart(index);
        assert_eq!(curves(&chart, "#1ABC9C"), [4], "slide {index}");
        assert_eq!(lines(&chart, "#27AE60").len(), 4, "slide {index}");
        assert_eq!(curves(&chart, "#27AE60"), [0; 4], "slide {index}");
    }
    assert_eq!(lines(&chart(1), "#12345626").len(), 4);
}

#[test]
fn a_value_axis_follows_the_first_category_of_a_reversed_bar_chart() {
    let chart = chart(2);
    let (_, axis_y, ..) = lines(&chart, "#C2185B")[0];
    let (_, top, _, height, _) = lines(&chart, "#16A085")[0];
    assert!((axis_y - top).abs() < 0.01 && height > 0.0);
    let texts = texts(&chart);
    let y = |want: &str| texts.iter().find(|text| text.0 == want).unwrap().3;
    assert!(y("6") < y("A") && y("A") < y("E"));
}
