#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct BoxPx {
    pub x: i32,
    pub y: i32,
    pub w: i32,
    pub h: i32,
}

pub fn split(work: BoxPx, dpi: u32) -> Option<(BoxPx, BoxPx)> {
    let side_min = scale(355, dpi);
    let office_min = scale(430, dpi);
    if work.w < side_min + office_min {
        return None;
    }
    let side = ((work.w * 32 + 50) / 100).max(side_min);
    let office = BoxPx {
        w: work.w - side,
        ..work
    };
    Some((
        office,
        BoxPx {
            x: work.x + office.w,
            w: side,
            ..work
        },
    ))
}

pub fn follow(work: BoxPx, frame: BoxPx, current_width: i32, dpi: u32) -> BoxPx {
    let w = current_width.max(scale(355, dpi)).min(work.w);
    let h = frame.h.max(scale(455, dpi)).min(work.h);
    BoxPx {
        x: (frame.x + frame.w).clamp(work.x, work.x + work.w - w),
        y: frame.y.clamp(work.y, work.y + work.h - h),
        w,
        h,
    }
}

fn scale(logical: i32, dpi: u32) -> i32 {
    (logical * dpi.max(96) as i32 + 48) / 96
}

pub fn matches_name(title: &str, name: &str) -> bool {
    if name.trim().is_empty() {
        return false;
    }
    let title = title.trim().to_lowercase();
    let name = name.to_lowercase();
    let stem = name.strip_suffix(".pptx").unwrap_or(&name);
    [&name[..], stem].iter().any(|n| {
        title.strip_prefix(n).is_some_and(|tail| {
            tail.is_empty() || tail.starts_with([' ', '–', '—', '-', ':', '[', '*'])
        })
    })
}
pub fn aligned(ppt: BoxPx, side: BoxPx) -> bool {
    (ppt.x + ppt.w - side.x).abs() <= 4
        && (ppt.y - side.y).abs() <= 4
        && (ppt.h - side.h).abs() <= 6
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn frame_name_and_observed_bounds() {
        assert!(matches_name(
            "周报-Live.pptx - PowerPoint",
            "周报-Live.pptx"
        ));
        assert!(matches_name(
            "Deck-Live [Compatibility Mode] - PowerPoint",
            "Deck-Live.pptx"
        ));
        assert!(!matches_name(
            "Deck-Live2.pptx - PowerPoint",
            "Deck-Live.pptx"
        ));
        assert!(!matches_name("Other.pptx - PowerPoint", ""));
        assert!(!matches_name("Other.pptx - PowerPoint", "Deck-Live.pptx"));
        let (a, b) = split(WORK, 144).unwrap();
        assert!(aligned(a, b));
        assert!(!aligned(a, BoxPx { x: b.x - 50, ..b }));
    }
    const WORK: BoxPx = BoxPx {
        x: -1920,
        y: 40,
        w: 1920,
        h: 1040,
    };
    #[test]
    fn adjacent_68_32_on_left_monitor() {
        let (ppt, side) = split(WORK, 96).unwrap();
        assert_eq!(ppt.w, 1306);
        assert_eq!(ppt.x + ppt.w, side.x);
        assert_eq!(side.x + side.w, 0);
        assert_eq!(follow(WORK, ppt, side.w, 96), side);
    }
    #[test]
    fn scaled_minimum_width() {
        let (_, side) = split(BoxPx { w: 1400, ..WORK }, 144).unwrap();
        assert_eq!(side.w, 533);
        assert!(split(BoxPx { w: 1100, ..WORK }, 144).is_none());
    }
    #[test]
    fn clamped_for_maximized_or_half_offscreen_window() {
        assert_eq!(
            follow(WORK, WORK, 500, 96),
            BoxPx {
                x: -500,
                w: 500,
                ..WORK
            }
        );
        let frame = BoxPx {
            x: -4000,
            y: 1000,
            w: 500,
            h: 300,
        };
        assert_eq!(
            follow(WORK, frame, 355, 96),
            BoxPx {
                x: -1920,
                y: 625,
                w: 355,
                h: 455
            }
        );
    }
    #[test]
    fn follow_preserves_user_width_and_vertical_alignment() {
        let frame = BoxPx {
            x: -1530,
            y: 70,
            w: 833,
            h: 836,
        };
        assert_eq!(
            follow(WORK, frame, 455, 120),
            BoxPx {
                x: -697,
                y: 70,
                w: 455,
                h: 836
            }
        );
    }
}
