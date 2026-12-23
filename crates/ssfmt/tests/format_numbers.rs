use ssfmt::{FormatOptions, NumberFormat};

#[test]
fn test_format_integer() {
    let fmt = NumberFormat::parse("0").unwrap();
    let opts = FormatOptions::default();

    assert_eq!(fmt.format(42.0, &opts), "42");
    assert_eq!(fmt.format(42.7, &opts), "43"); // Rounds
}

#[test]
fn test_format_decimal() {
    let fmt = NumberFormat::parse("0.00").unwrap();
    let opts = FormatOptions::default();

    assert_eq!(fmt.format(42.0, &opts), "42.00");
    assert_eq!(fmt.format(42.567, &opts), "42.57");
}

#[test]
fn test_format_thousands() {
    let fmt = NumberFormat::parse("#,##0").unwrap();
    let opts = FormatOptions::default();

    assert_eq!(fmt.format(1234567.0, &opts), "1,234,567");
    assert_eq!(fmt.format(123.0, &opts), "123");
}

#[test]
fn test_format_percentage() {
    let fmt = NumberFormat::parse("0%").unwrap();
    let opts = FormatOptions::default();

    assert_eq!(fmt.format(0.42, &opts), "42%");
    assert_eq!(fmt.format(1.5, &opts), "150%");
}

#[test]
fn test_format_rounds_half_stored_just_below() {
    let opts = FormatOptions::default();

    for (value, code, expected) in [
        (0.575, "0%", "58%"),
        (0.285, "0%", "29%"),
        (0.145, "0%", "15%"),
        (-0.575, "0%", "-58%"),
        (1.005, "0.00", "1.01"),
        (8.575, "$#,##0.00", "$8.58"),
        (0.5749999, "0%", "57%"),
        (1.00499999, "0.00", "1.00"),
    ] {
        let fmt = NumberFormat::parse(code).unwrap();
        assert_eq!(fmt.format(value, &opts), expected, "{value} as {code}");
    }
}

#[test]
fn test_format_hash_placeholder() {
    let fmt = NumberFormat::parse("#.##").unwrap();
    let opts = FormatOptions::default();

    assert_eq!(fmt.format(42.5, &opts), "42.5");
    assert_eq!(fmt.format(42.0, &opts), "42.");
}

#[test]
fn test_format_negative_section() {
    let fmt = NumberFormat::parse("0;-0").unwrap();
    let opts = FormatOptions::default();

    assert_eq!(fmt.format(42.0, &opts), "42");
    assert_eq!(fmt.format(-42.0, &opts), "-42");
}

#[test]
fn test_three_section_format_zero_shows_text() {
    // 3-section format: positive;negative;zero
    // Zero values should use the 3rd section which is literal "--"
    let fmt = NumberFormat::parse("$#,##0;($#,##0);\"--\"").unwrap();
    let opts = FormatOptions::default();

    assert_eq!(fmt.format(1234.0, &opts), "$1,234");
    assert_eq!(fmt.format(-1234.0, &opts), "($1,234)");
    assert_eq!(fmt.format(0.0, &opts), "--");
}

#[test]
fn test_three_section_zero_with_underscore_paren() {
    // Common accounting format with _) alignment spacers
    let fmt = NumberFormat::parse("$#,##0_);($#,##0);\"--\"").unwrap();
    let opts = FormatOptions::default();

    assert_eq!(fmt.format(1234.0, &opts), "$1,234 ");
    assert_eq!(fmt.format(-1234.0, &opts), "($1,234)");
    assert_eq!(fmt.format(0.0, &opts), "--");
}

#[test]
fn test_three_section_zero_with_locale_code() {
    // Format with locale code prefix [$-409] (en-US)
    let fmt = NumberFormat::parse("[$-409]$#,##0;($#,##0);\"--\"").unwrap();
    let opts = FormatOptions::default();

    assert_eq!(fmt.format(0.0, &opts), "--");
}

#[test]
fn test_three_section_zero_unquoted_dashes() {
    // Some files store the dashes without quotes
    let fmt = NumberFormat::parse("$#,##0;($#,##0);--").unwrap();
    let opts = FormatOptions::default();

    assert_eq!(fmt.format(0.0, &opts), "--");
}
