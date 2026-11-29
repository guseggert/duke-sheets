use duke_sheets_core::style::Color;

/// Automatic foreground color as written by Excel in BrtFill (xColorType=1, fValidRGB=1, index=64).
pub(crate) const AUTO_FOREGROUND_INDEXED: [u8; 8] =
    [0x03, 0x40, 0x00, 0x00, 0x00, 0x00, 0x00, 0xFF];

/// Encode a `Color` into an 8-byte `[MS-XLSB]` §2.5.52 `BrtColor` structure.
///
/// Byte 0 packs `fValidRGB` in bit 0 and `xColorType` in bits 1..7:
/// - `0`: Auto
/// - `1`: Indexed palette color (index in byte 1)
/// - `2`: RGBA (`fValidRGB=1` -> byte 0 = `0x05`, byte 1 = `0xFF`, RGBA in bytes 4..8)
/// - `3`: Theme color (theme slot in byte 1, tint `i16` in bytes 2..4)
pub(crate) fn encode_brt_color(color: &Color) -> [u8; 8] {
    let mut buf = [0u8; 8];
    match color {
        Color::Auto => {}
        Color::Indexed(idx) => {
            buf[0] = 1 << 1;
            buf[1] = *idx;
        }
        Color::Rgb { r, g, b } => {
            buf[0] = (2 << 1) | 1;
            buf[1] = 0xFF;
            buf[4] = *r;
            buf[5] = *g;
            buf[6] = *b;
            buf[7] = 0xFF;
        }
        Color::Argb { a, r, g, b } => {
            buf[0] = (2 << 1) | 1;
            buf[1] = 0xFF;
            buf[4] = *r;
            buf[5] = *g;
            buf[6] = *b;
            buf[7] = *a;
        }
        Color::Theme { index, tint } => {
            buf[0] = 3 << 1;
            buf[1] = *index;
            let tint_i16 = (tint.clamp(-1.0, 1.0) * 32767.0).round() as i16;
            buf[2..4].copy_from_slice(&tint_i16.to_le_bytes());
        }
    }
    buf
}

/// Parse an 8-byte `[MS-XLSB]` §2.5.52 `BrtColor` structure starting at `off`.
pub(crate) fn parse_brt_color(buf: &[u8], off: usize) -> Color {
    if off + 8 > buf.len() {
        return Color::Auto;
    }
    let color_type = buf[off] >> 1;
    let index = buf[off + 1];
    let tint_raw = i16::from_le_bytes([buf[off + 2], buf[off + 3]]);
    let r = buf[off + 4];
    let g = buf[off + 5];
    let b = buf[off + 6];
    let a = buf[off + 7];

    match color_type {
        0 => Color::Auto,
        1 => {
            if index == 64 || index == 65 {
                Color::Auto
            } else {
                Color::Indexed(index)
            }
        }
        2 => {
            if a == 0xFF {
                Color::Rgb { r, g, b }
            } else {
                Color::Argb { a, r, g, b }
            }
        }
        3 => {
            let tint = tint_raw as f64 / 32767.0;
            Color::Theme { index, tint }
        }
        _ => Color::Auto,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn encodes_and_parses_all_color_variants() {
        let rgb = encode_brt_color(&Color::rgb(0xFF, 0x12, 0x34));
        assert_eq!(rgb, [0x05, 0xFF, 0x00, 0x00, 0xFF, 0x12, 0x34, 0xFF]);
        assert_eq!(parse_brt_color(&rgb, 0), Color::rgb(0xFF, 0x12, 0x34));

        let argb = encode_brt_color(&Color::argb(0x80, 0x10, 0x20, 0x30));
        assert_eq!(argb, [0x05, 0xFF, 0x00, 0x00, 0x10, 0x20, 0x30, 0x80]);
        assert_eq!(
            parse_brt_color(&argb, 0),
            Color::argb(0x80, 0x10, 0x20, 0x30)
        );

        let idx = encode_brt_color(&Color::Indexed(10));
        assert_eq!(idx[0], 0x02);
        assert_eq!(idx[1], 10);
        assert_eq!(parse_brt_color(&idx, 0), Color::Indexed(10));

        // Excel sets fValidRGB=1 (0x03) on indexed colors when RGBA is cached.
        assert_eq!(
            parse_brt_color(&[0x03, 10, 0, 0, 0xFF, 0, 0, 0xFF], 0),
            Color::Indexed(10)
        );
        assert_eq!(parse_brt_color(&AUTO_FOREGROUND_INDEXED, 0), Color::Auto);
        assert_eq!(
            parse_brt_color(&[0x03, 65, 0, 0, 0xFF, 0xFF, 0xFF, 0xFF], 0),
            Color::Auto
        );

        let theme = encode_brt_color(&Color::Theme {
            index: 4,
            tint: 0.5,
        });
        assert_eq!(theme[0], 0x06);
        assert_eq!(theme[1], 4);
        match parse_brt_color(&theme, 0) {
            Color::Theme { index, tint } => {
                assert_eq!(index, 4);
                assert!((tint - 0.5).abs() < 1e-4);
            }
            other => panic!("expected Theme, got {other:?}"),
        }

        // Excel writes 0x07 (fValidRGB=1, xColorType=3) for theme colors with cached RGBA.
        assert_eq!(
            parse_brt_color(&[0x07, 1, 0, 0, 0, 0, 0, 0xFF], 0),
            Color::Theme {
                index: 1,
                tint: 0.0
            }
        );

        // Excel writes 0x01 (fValidRGB=1, xColorType=0) for empty border edges.
        assert_eq!(
            parse_brt_color(&[0x01, 0, 0, 0, 0, 0, 0, 0], 0),
            Color::Auto
        );
        assert_eq!(
            parse_brt_color(&encode_brt_color(&Color::Auto), 0),
            Color::Auto
        );
    }
}
