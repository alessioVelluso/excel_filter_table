# excel_filter_table

A Flutter/Dart library to build styled Excel tables with dynamic AutoFilters, built on top of the [`excel`](https://pub.dev/packages/excel) package.

The `excel` package provides no native API for AutoFilter, freeze panes, or per-column filter presets. This library fills that gap by:

1. Providing a fluent builder (`ExcelTableBuilder`) that writes styled headers, body rows, zebra striping, date formatting, and column widths onto any `Sheet`.
2. Providing a post-processor (`ExcelPostProcessor`) that injects AutoFilter and freeze pane directly into the OOXML XML after `Excel.save()`, including a LibreOffice-compatible `_FilterDatabase` defined name.

***

## Features

- Styled header row with customisable `CellStyle`
- Automatic zebra striping for body rows
- Correct `numberFormat` for `DateCellValue` and `DateTimeCellValue`
- Per-column width override or autofit
- AutoFilter injection with typed filter presets (`text`, `number`, `boolean`, `date`)
- Freeze pane injection
- LibreOffice compatibility via `_xlnm._FilterDatabase` defined name
- Fluent `Sheet.buildTable(...)` extension

***

## Installation

Add the dependency to your `pubspec.yaml`:

```bash
flutter pub add excel_filter_table 
```

***

## Quick Start

```dart
import 'package:excel/excel.dart';
import 'package:excel_filter_table/excel_filter_table.dart';

void main() {
  final ex = Excel.createExcel();
  ex.delete('Sheet1');
  final sheet = ex['Employees'];
  ex.setDefaultSheet('Employees');

  final range = sheet.buildTable(
    headers: ['Name', 'Age', 'Active', 'Hired on'],
    rows: [
      [
        TextCellValue('Mario Rossi'),
        IntCellValue(30),
        BoolCellValue(true),
        DateCellValue(year: 2020, month: 1, day: 15),
      ],
      [
        TextCellValue('Laura Bianchi'),
        IntCellValue(25),
        BoolCellValue(false),
        DateCellValue(year: 2021, month: 6, day: 1),
      ],
    ],
    config: const TableConfig(
      startRow: 1,   // one empty padding row above
      startCol: 1,   // one empty padding column to the left
      columns: {
        0: ColumnConfig(width: 25),
        1: ColumnConfig(width: 8),
        2: ColumnConfig(width: 10),
        3: ColumnConfig(width: 16),
      },
    ),
  );

  final autoFilterRef = ExcelPostProcessor.buildAutoFilterRef(range);

  final finalBytes = ExcelPostProcessor.process(
    xlsxBytes: ex.save()!,
    autoFilterRef: autoFilterRef,
    sheetName: 'Employees',
    filterTypes: {
      0: FilterType.text,
      1: FilterType.number,
      2: FilterType.boolean,
      3: FilterType.date,
    },
  );

  File('employees.xlsx').writeAsBytesSync(finalBytes);
}
```

***

## API Reference

### `TableConfig`

Global configuration passed to `ExcelTableBuilder`.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `startRow` | `int` | `0` | First row index (0-based). Increase to add top padding. |
| `startCol` | `int` | `0` | First column index (0-based). Increase to add left padding. |
| `headerStyle` | `CellStyle?` | `defaultHeaderStyle` | Style applied to the header row. |
| `headerRowHeight` | `double?` | `null` | Header row height in points. |
| `alternateRowStyle` | `CellStyle?` | `defaultAlternateStyle` | Style applied to odd body rows (zebra striping). |
| `columns` | `Map<int, ColumnConfig>` | `{}` | Per-column configuration, keyed by 0-based column index. |

#### Default styles

| Style | Description |
|---|---|
| `TableConfig.defaultHeaderStyle` | Dark slate background (`#2F4F4F`), white bold text, centered, thin borders. |
| `TableConfig.defaultBodyStyle` | No background, thin borders. |
| `TableConfig.defaultAlternateStyle` | Light gray background (`#F2F2F2`), thin borders. |

***

### `ColumnConfig`

Per-column overrides.

| Parameter | Type | Description |
|---|---|---|
| `width` | `double?` | Fixed column width in characters. If `null`, autofit is applied. |
| `bodyStyle` | `CellStyle?` | Custom style for all body cells in this column. Overrides default and alternate styles. |
| `filterType` | `FilterType?` | Hint for the filter type (currently informational; use `ExcelPostProcessor.process` `filterTypes` for the actual injection). |

***

### `ExcelTableBuilderExtension`

A convenience extension on `Sheet`:

```dart
CellRange buildTable({
  required List<String> headers,
  required List<List<CellValue?>> rows,
  TableConfig config = const TableConfig(),
})
```

Returns the `CellRange` occupied by the table (from header cell to last data cell inclusive). Pass the range to `ExcelPostProcessor.buildAutoFilterRef`.

***

### `ExcelPostProcessor`

Post-processes the `.xlsx` bytes produced by `Excel.save()`.

#### `buildAutoFilterRef(CellRange range) → String`

Computes the AutoFilter ref string (e.g. `"B2:E52"`) from a `CellRange`.

#### `process({...}) → List<int>`

| Parameter | Type | Default | Description |
|---|---|---|---|
| `xlsxBytes` | `List<int>` | required | Output of `Excel.save()`. |
| `sheetIndex` | `int` | `0` | 0-based index of the target sheet. |
| `autoFilterRef` | `String?` | `null` | AutoFilter range (e.g. `"B2:E52"`). If `null`, no filter is injected. |
| `sheetName` | `String?` | `null` | Sheet name as shown in tabs. Required for LibreOffice compatibility. |
| `freezeRow` | `int?` | `null` | Number of rows to freeze from the top. `1` = header only, `2` = one padding row + header. If `null`, no freeze is applied. |
| `filterTypes` | `Map<int, FilterType>` | `{}` | Per-column filter XML presets. Key is 0-based column index relative to the filter range. |

***

### `FilterType`

| Value | Description |
|---|---|
| `FilterType.text` | Standard text dropdown filter. |
| `FilterType.number` | Numeric comparison filter preset. |
| `FilterType.boolean` | Presets both `true` and `false` options. |
| `FilterType.date` | Date filter (standard dropdown). |
| `FilterType.none` | No `<filterColumn>` tag injected for this column. |

***

## LibreOffice Compatibility

LibreOffice requires a `_xlnm._FilterDatabase` defined name in `workbook.xml` to treat an injected `<autoFilter>` as interactive. `ExcelPostProcessor.process` handles this automatically when `sheetName` is provided.

> **Note**: Microsoft Excel does not require this entry — AutoFilters work without it. Providing `sheetName` is harmless for Excel files and recommended for maximum compatibility.

***

## Running the Tests

```bash
flutter test -r expanded
```

***

## License

MIT — see [LICENSE](LICENSE).