# Duke Sheets

A library for reading, writing, manipulating, and evaluating Excel spreadsheets.

Includes bindings for:

- [Python](https://pypi.org/project/duke-sheets/)
- [NodeJS](https://www.npmjs.com/package/@dukelib/sheets)
- [WebAssembly](https://www.npmjs.com/package/@dukelib/sheets-wasm)
- Rust

Duke Sheets includes an extensive test suite:

- Formula tests covering Excel's documentation cases
- Compatibility & parity tests against both LibreOffice and Excel
- Fuzz testing
- Performance benchmarks
- Corpus testing on real-world spreadsheets

Duke Sheets has a multithreaded formula engine which can evaluate millions of formulas per second, and has been profiled against some of the most complex financial spreadsheets in the world.

Supported file formats: `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xlsb`, `.xls`, `.csv`

Duke Sheets supports all formulas, except ones that don't make sense such as `CALL` and `REGISTER.ID`. Even formulas such as [WEBSERVICE](https://support.microsoft.com/en-us/office/webservice-function-0546a35a-ecc6-4739-aed7-c0b7ce1562c4) are supported. Most workbook metadata is also supported such as formatting, images, charts, etc. Some advanced features are still in progress (e.g., pivot tables).

> [!WARNING]
> Duke Sheets is in alpha. Its API is not yet stable.

### Feature Coverage

See [FEATURES.md](FEATURES.md) for the per-feature support matrix.

## Node.js / TypeScript

```bash
npm install @dukelib/sheets
```
```typescript
import { Workbook } from '@dukelib/sheets';

const wb = new Workbook();
const sheet = wb.getSheet(0);

sheet.setCell('A1', 10);
sheet.setCell('A2', 20);
sheet.setFormula('A3', '=A1+A2');
sheet.setCellStyle('A1', {
  font: { bold: true, color: { hex: 'FFFFFF' } },
  fill: { fillType: 'solid', color: { hex: '1F4E79' } },
});

wb.calculate();
console.log(sheet.getCalculatedValue('A3').asNumber()); // 30

wb.save('output.xlsx');
```

Open existing files from disk, bytes, or CSV strings:

```typescript
const wb = Workbook.open('input.xlsx');
const wb2 = Workbook.fromBytes(buffer);
const wb3 = Workbook.fromCsvString('a,b,c\n1,2,3');
```

Async versions run on separate threads so the event loop stays free:

```typescript
import { openAsync } from '@dukelib/sheets';

const wb = await openAsync('large-file.xlsx');
await wb.calculateAsync();
await wb.saveAsync('output.xlsx');
```

50+ accessors for styles, comments, hyperlinks, tables,
conditional formatting, data validations, merged regions, page setup, and more.

## Python

```bash
pip install duke-sheets
```

```python
import duke_sheets

wb = duke_sheets.Workbook()
sheet = wb.get_sheet(0)

sheet.set_cell("A1", 10)
sheet.set_cell("A2", 20)
sheet.set_formula("A3", "=A1+A2")
sheet.set_cell_style("A1", {
    "font": {"bold": True, "color": {"hex": "FFFFFF"}},
    "fill": {"fill_type": "solid", "color": {"hex": "1F4E79"}},
})

wb.calculate()
print(sheet.get_calculated_value("A3").as_number())  # 30.0

wb.save("output.xlsx")
```

Open existing files:

```python
wb = duke_sheets.Workbook.open("input.xlsx")
wb = duke_sheets.Workbook.from_bytes(data)
wb = duke_sheets.Workbook.from_csv_string("a,b,c\n1,2,3")
```

Same 50+ accessors as the Node.js API: cell styles, formatted values,
comments, hyperlinks, tables, freeze panes, page setup, etc.

## WebAssembly

```bash
npm install @dukelib/sheets-wasm
```

```javascript
import { Workbook } from '@dukelib/sheets-wasm';

const wb = new Workbook();
const sheet = wb.getSheet(0);

sheet.setCell('A1', 10);
sheet.setCell('A2', 20);
sheet.setFormula('A3', '=A1+A2');

const stats = wb.calculate();
console.log(sheet.getCalculatedValue('A3').asNumber()); // 30
```

Load files from bytes or CSV:

```javascript
const wb = Workbook.fromBytes(uint8Array);
const wb2 = Workbook.loadCsvString('a,b,c\n1,2,3');

// Export back out
const xlsxBytes = wb.saveXlsxBytes();   // Uint8Array
const csvString = wb.saveCsvString();    // string
```

## Rust

Add to your `Cargo.toml`:

```toml
[dependencies]
duke-sheets = { git = "https://github.com/guseggert/duke-sheets.git", features = ["full"] }
```

```rust
use duke_sheets::prelude::*;

fn main() -> Result<()> {
    let mut workbook = Workbook::new();

    let sheet = workbook.worksheet_mut(0).unwrap();
    sheet.set_name("Sales Data")?;

    sheet.set_cell_value("A1", "Product")?;
    sheet.set_cell_value("B1", "Revenue")?;
    sheet.set_cell_value("A2", "Widget")?;
    sheet.set_cell_value("B2", 1500.0)?;

    sheet.set_cell_formula("B5", "=SUM(B2:B4)")?;

    let header_style = Style::new().bold(true);
    sheet.set_cell_style("A1", &header_style)?;
    sheet.set_cell_style("B1", &header_style)?;

    workbook.save("sales.xlsx")?;

    Ok(())
}
```

<!-- BENCHMARKS:START -->
### Benchmarks

> Last updated: 2026-11-27 &middot; commit [`1649c07`](../../commit/1649c07)
>
> `cargo bench --features full -p duke-sheets`

| Group | Case | Library | Time |
|-------|------|---------|------|
| xlsx_read/100_cells | - | calamine | 98.02 µs |
| xlsx_read/100_cells | - | duke-sheets | 276.5 µs |
| xlsx_read/100_cells | - | umya-spreadsheet | 312.4 µs |
| xlsx_read/10k_cells | - | calamine | 5.651 ms |
| xlsx_read/10k_cells | - | duke-sheets | 10.72 ms |
| xlsx_read/10k_cells | - | umya-spreadsheet | 13.99 ms |
| xlsx_read/1k_cells | - | calamine | 600.4 µs |
| xlsx_read/1k_cells | - | duke-sheets | 1.253 ms |
| xlsx_read/1k_cells | - | umya-spreadsheet | 1.587 ms |
| xlsx_write_serialize/100_cells | - | duke-sheets | 407.5 µs |
| xlsx_write_serialize/100_cells | - | umya-spreadsheet | 451.8 µs |
| xlsx_write_serialize/10k_cells | - | duke-sheets | 20.47 ms |
| xlsx_write_serialize/10k_cells | - | umya-spreadsheet | 17.4 ms |
| xlsx_write_serialize/1k_cells | - | duke-sheets | 1.949 ms |
| xlsx_write_serialize/1k_cells | - | umya-spreadsheet | 1.852 ms |
| xlsx_write_full/100_cells | - | duke-sheets | 421.3 µs |
| xlsx_write_full/100_cells | - | rust_xlsxwriter | 440.9 µs |
| xlsx_write_full/100_cells | - | umya-spreadsheet | 565.7 µs |
| xlsx_write_full/10k_cells | - | duke-sheets | 21.35 ms |
| xlsx_write_full/10k_cells | - | rust_xlsxwriter | 13.99 ms |
| xlsx_write_full/10k_cells | - | umya-spreadsheet | 23.45 ms |
| xlsx_write_full/1k_cells | - | duke-sheets | 2.052 ms |
| xlsx_write_full/1k_cells | - | rust_xlsxwriter | 1.475 ms |
| xlsx_write_full/1k_cells | - | umya-spreadsheet | 2.418 ms |
| csv_read/100_cells | - | duke-sheets | 35.22 µs |
| csv_read/10k_cells | - | duke-sheets | 995.4 µs |
| csv_read/1k_cells | - | duke-sheets | 129.7 µs |
| csv_write/100_cells | - | duke-sheets | 9.205 µs |
| csv_write/10k_cells | - | duke-sheets | 1.156 ms |
| csv_write/1k_cells | - | duke-sheets | 93.57 µs |
| formula_parse/complex | - | - | 15.16 µs |
| formula_parse/medium | - | - | 7.467 µs |
| formula_parse/simple | - | - | 2.049 µs |
| formula_parse/throughput_1000 | - | - | 790 µs |
| calculation/linear_chain | 100 | - | 74.17 µs |
| calculation/linear_chain | 500 | - | 379.4 µs |
| calculation/linear_chain | 1000 | - | 781.8 µs |
| calculation/fan_out | 26 | - | 65.46 µs |
| calculation/fan_out | 52 | - | 150.1 µs |
| calculation/fan_out | 100 | - | 334.5 µs |
| calculation/fan_out | 200 | - | 837.7 µs |
| calculation/cross_sheet | 100 | - | 104.8 µs |
| calculation/cross_sheet | 500 | - | 491.9 µs |
| calculation/cross_sheet | 1000 | - | 978.2 µs |
| calculation/cross_sheet | 5000 | - | 4.383 ms |
| calculation/mixed | 100 | - | 154.6 µs |
| calculation/mixed | 500 | - | 683 µs |
| calculation/mixed | 1000 | - | 1.355 ms |
| calculation/repeated_lookups | - | repeated_lookups | 243.9 ms |
<!-- BENCHMARKS:END -->

## License

MIT
