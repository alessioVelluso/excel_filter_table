/// excel_table
///
/// A Flutter/Dart library to build styled Excel tables with dynamic AutoFilters
/// on top of the [excel](https://pub.dev/packages/excel) package.
///
/// ### Basic usage
/// ```dart
/// import 'package:excel/excel.dart';
/// import 'package:excel_table/excel_filter_table.dart';
///
/// final ex = Excel.createExcel();
/// ex.delete('Sheet1');
/// final sheet = ex['Employees'];
/// ex.setDefaultSheet('Employees');
///
/// final range = sheet.buildTable(
///   headers: ['Name', 'Age', 'Active', 'Hired on'],
///   rows: [
///     [TextCellValue('Mario'), IntCellValue(30), BoolCellValue(true), DateCellValue(year:2020,month:1,day:15)],
///     [TextCellValue('Laura'), IntCellValue(25), BoolCellValue(false), DateCellValue(year:2021,month:6,day:1)],
///   ],
///   config: const TableConfig(startRow: 1, startCol: 1),
/// );
///
/// final autoFilterRef = ExcelPostProcessor.buildAutoFilterRef(range);
/// final bytes = ExcelPostProcessor.process(
///   xlsxBytes: ex.save()!,
///   autoFilterRef: autoFilterRef,
///   sheetName: 'Employees',
///   filterTypes: {0: FilterType.text, 1: FilterType.number},
/// );
/// ```
library excel_filter_table;

import 'dart:convert';
import 'package:archive/archive.dart';
import 'package:excel/excel.dart';

// ─────────────────────────────────────────────
// Enums
// ─────────────────────────────────────────────

/// The type of AutoFilter to apply to a column.
///
/// Used in [ExcelPostProcessor.process] via the [filterTypes] parameter.
/// Each value controls the `<filterColumn>` XML preset injected into the sheet.
enum FilterType {
  /// Text filter — default for [TextCellValue].
  text,

  /// Numeric filter — for [IntCellValue] and [DoubleCellValue].
  number,

  /// Boolean filter — for [BoolCellValue]. Presets both `true` and `false` options.
  boolean,

  /// Date filter — for [DateCellValue] and [DateTimeCellValue].
  date,

  /// No filter applied to this column.
  none,
}

// ─────────────────────────────────────────────
// Models
// ─────────────────────────────────────────────

/// Represents the cell range occupied by a built table,
/// from the header cell to the last data cell (inclusive).
class CellRange {
  /// Top-left cell of the table (header row, first column).
  final CellIndex start;

  /// Bottom-right cell of the table (last data row, last column).
  final CellIndex end;

  const CellRange(this.start, this.end);
}

/// Per-column configuration for [ExcelTableBuilder].
class ColumnConfig {
  /// Overrides the auto-detected [FilterType] for this column.
  final FilterType? filterType;

  /// Fixed column width in characters. If null, autofit is applied.
  final double? width;

  /// Custom [CellStyle] for body cells in this column.
  /// If provided, overrides all default and alternate row styles.
  final CellStyle? bodyStyle;

  const ColumnConfig({this.filterType, this.width, this.bodyStyle});
}

/// Global configuration for [ExcelTableBuilder].
class TableConfig {
  /// Starting row index (0-based). Use to add top padding rows. Default: `0`.
  final int startRow;

  /// Starting column index (0-based). Use to add left padding columns. Default: `0`.
  final int startCol;

  /// Style applied to header cells. Defaults to [TableConfig.defaultHeaderStyle].
  final CellStyle? headerStyle;

  /// Height in points of the header row. If null, Excel default is used.
  final double? headerRowHeight;

  /// Style applied to even-indexed body rows (zebra striping).
  /// Defaults to [TableConfig.defaultAlternateStyle].
  final CellStyle? alternateRowStyle;

  /// Per-column configuration, keyed by column index (0-based).
  final Map<int, ColumnConfig> columns;

  const TableConfig({
    this.startRow = 0,
    this.startCol = 0,
    this.headerStyle,
    this.headerRowHeight,
    this.alternateRowStyle,
    this.columns = const {},
  });

  /// Default header style: dark background, white bold text, thin borders.
  static CellStyle get defaultHeaderStyle => CellStyle(
    bold: true,
    fontColorHex: ExcelColor.fromHexString('#FFFFFF'),
    backgroundColorHex: ExcelColor.fromHexString('#2F4F4F'),
    horizontalAlign: HorizontalAlign.Center,
    verticalAlign: VerticalAlign.Center,
    topBorder: Border(borderStyle: BorderStyle.Thin),
    bottomBorder: Border(borderStyle: BorderStyle.Thin),
    leftBorder: Border(borderStyle: BorderStyle.Thin),
    rightBorder: Border(borderStyle: BorderStyle.Thin),
  );

  /// Default body style: thin borders, no background.
  static CellStyle get defaultBodyStyle => CellStyle(
    topBorder: Border(borderStyle: BorderStyle.Thin),
    bottomBorder: Border(borderStyle: BorderStyle.Thin),
    leftBorder: Border(borderStyle: BorderStyle.Thin),
    rightBorder: Border(borderStyle: BorderStyle.Thin),
  );

  /// Default alternate row style: light gray background, thin borders.
  static CellStyle get defaultAlternateStyle => CellStyle(
    backgroundColorHex: ExcelColor.fromHexString('#F2F2F2'),
    topBorder: Border(borderStyle: BorderStyle.Thin),
    bottomBorder: Border(borderStyle: BorderStyle.Thin),
    leftBorder: Border(borderStyle: BorderStyle.Thin),
    rightBorder: Border(borderStyle: BorderStyle.Thin),
  );
}

// ─────────────────────────────────────────────
// Builder
// ─────────────────────────────────────────────

/// Builds a styled Excel table on a [Sheet] from the `excel` package.
///
/// Writes headers, body rows, column widths, and row heights.
/// AutoFilter and freeze pane are **not** handled here — use
/// [ExcelPostProcessor.process] on the final bytes after `Excel.save()`.
class ExcelTableBuilder {
  /// Column header labels.
  final List<String> headers;

  /// Table data rows. Each row must be aligned with [headers].
  final List<List<CellValue?>> rows;

  /// Table layout and style configuration.
  final TableConfig config;

  ExcelTableBuilder({
    required this.headers,
    required this.rows,
    this.config = const TableConfig(),
  });

  /// Writes the table onto [sheet] and returns the occupied [CellRange].
  ///
  /// The returned range can be passed to [ExcelPostProcessor.buildAutoFilterRef].
  CellRange build(Sheet sheet) {
    final sr = config.startRow;
    final sc = config.startCol;
    final totalCols = headers.length;
    final totalRows = rows.length;

    _writeHeader(sheet, sr, sc);
    _writeBody(sheet, sr + 1, sc);
    _applyColumnWidths(sheet, sc, totalCols);

    if (config.headerRowHeight != null) {
      sheet.setRowHeight(sr, config.headerRowHeight!);
    }

    return CellRange(
      CellIndex.indexByColumnRow(columnIndex: sc, rowIndex: sr),
      CellIndex.indexByColumnRow(
          columnIndex: sc + totalCols - 1, rowIndex: sr + totalRows),
    );
  }

  void _writeHeader(Sheet sheet, int row, int startCol) {
    final style = config.headerStyle ?? TableConfig.defaultHeaderStyle;
    for (var c = 0; c < headers.length; c++) {
      final cell = sheet.cell(
        CellIndex.indexByColumnRow(columnIndex: startCol + c, rowIndex: row),
      );
      cell.value = TextCellValue(headers[c]);
      cell.cellStyle = style;
    }
  }

  void _writeBody(Sheet sheet, int startRow, int startCol) {
    for (var r = 0; r < rows.length; r++) {
      final rowData = rows[r];
      final isAlternate = r.isOdd;

      for (var c = 0; c < headers.length; c++) {
        final cell = sheet.cell(
          CellIndex.indexByColumnRow(
              columnIndex: startCol + c, rowIndex: startRow + r),
        );

        final value = c < rowData.length ? rowData[c] : null;
        if (value != null) cell.value = value;

        final colCfg = config.columns[c];
        final isDate = value is DateCellValue;
        final isDateTime = value is DateTimeCellValue;

        if (colCfg?.bodyStyle != null) {
          cell.cellStyle = colCfg!.bodyStyle;
        } else if (isDate || isDateTime) {
          // Date cells require an explicit date numberFormat — the excel package
          // throws if a numeric/general format is applied to DateCellValue.
          final baseStyle = isAlternate
              ? (config.alternateRowStyle ?? TableConfig.defaultAlternateStyle)
              : TableConfig.defaultBodyStyle;
          final dateFormat = isDateTime
              ? CustomDateTimeNumFormat(formatCode: 'dd/mm/yyyy hh:mm')
              : CustomDateTimeNumFormat(formatCode: 'dd/mm/yyyy');
          cell.cellStyle = baseStyle.copyWith(numberFormat: dateFormat);
        } else if (isAlternate) {
          cell.cellStyle =
              config.alternateRowStyle ?? TableConfig.defaultAlternateStyle;
        } else {
          cell.cellStyle = TableConfig.defaultBodyStyle;
        }
      }
    }
  }

  void _applyColumnWidths(Sheet sheet, int startCol, int totalCols) {
    for (var c = 0; c < totalCols; c++) {
      final colCfg = config.columns[c];
      if (colCfg?.width != null) {
        sheet.setColumnWidth(startCol + c, colCfg!.width!);
      } else {
        sheet.setColumnAutoFit(startCol + c);
      }
    }
  }
}

// ─────────────────────────────────────────────
// Sheet extension
// ─────────────────────────────────────────────

/// Convenience extension on [Sheet] for fluent table building.
extension ExcelTableBuilderExtension on Sheet {
  /// Builds and writes a table directly onto this sheet.
  ///
  /// Returns the [CellRange] occupied by the table.
  /// Pass it to [ExcelPostProcessor.buildAutoFilterRef] to compute the filter ref.
  ///
  /// ```dart
  /// final range = sheet.buildTable(
  ///   headers: ['Name', 'Age'],
  ///   rows: [[TextCellValue('Mario'), IntCellValue(30)]],
  /// );
  /// ```
  CellRange buildTable({
    required List<String> headers,
    required List<List<CellValue?>> rows,
    TableConfig config = const TableConfig(),
  }) {
    return ExcelTableBuilder(headers: headers, rows: rows, config: config)
        .build(this);
  }
}

// ─────────────────────────────────────────────
// Post-processor
// ─────────────────────────────────────────────

/// Post-processes the `.xlsx` bytes produced by `Excel.save()` to inject
/// AutoFilter and freeze pane directly into the OOXML sheet XML.
///
/// The `excel` package does not expose native APIs for AutoFilter or freeze pane,
/// so this class modifies the ZIP archive after saving.
class ExcelPostProcessor {
  /// Computes the AutoFilter ref string (e.g. `"B2:E52"`) from a [CellRange].
  ///
  /// Pass this to [process] as [autoFilterRef].
  static String buildAutoFilterRef(CellRange range) {
    final startCol = range.start.columnIndex;
    final endCol = range.end.columnIndex;
    final headerRow = range.start.rowIndex;
    final lastDataRow = range.end.rowIndex;

    return '${_colLetter(startCol)}${headerRow + 1}'
        ':${_colLetter(endCol)}${lastDataRow + 1}';
  }

  /// Post-processes `.xlsx` bytes to inject AutoFilter and/or freeze pane.
  ///
  /// - [xlsxBytes]     — output of `Excel.save()`
  /// - [sheetIndex]    — 0-based sheet index (default: `0`)
  /// - [autoFilterRef] — e.g. `"A1:D51"`, computed via [buildAutoFilterRef]
  /// - [sheetName]     — sheet name as shown in Excel tabs, required for LibreOffice compatibility
  /// - [freezeRow]     — number of rows to freeze from the top (e.g. `1` = header only, `2` = padding + header)
  /// - [filterTypes]   — map of column index → [FilterType] for AutoFilter XML presets
  static List<int> process({
    required List<int> xlsxBytes,
    int sheetIndex = 0,
    String? autoFilterRef,
    String? sheetName,
    int? freezeRow,
    Map<int, FilterType> filterTypes = const {},
  }) {
    final archive = ZipDecoder().decodeBytes(xlsxBytes);
    final sheetPath = 'xl/worksheets/sheet${sheetIndex + 1}.xml';
    final newArchive = Archive();

    for (final file in archive) {
      if (file.name == sheetPath && file.isFile) {
        var xml = utf8.decode(file.content as List<int>);

        if (autoFilterRef != null && !xml.contains('<autoFilter')) {
          final filterColsXml = _buildFilterColumnsXml(filterTypes);
          final autoFilterTag =
              '<autoFilter ref="$autoFilterRef">$filterColsXml</autoFilter>';
          xml = xml.contains('<sheetData/>')
              ? xml.replaceFirst('<sheetData/>', '<sheetData/>$autoFilterTag')
              : xml.replaceFirst('</sheetData>', '</sheetData>$autoFilterTag');
        }

        if (freezeRow != null && freezeRow > 0) {
          final topLeftCell = 'A${freezeRow + 1}';
          final paneXml =
              '<pane ySplit="$freezeRow" topLeftCell="$topLeftCell" '
              'activePane="bottomLeft" state="frozen"/>'
              '<selection pane="bottomLeft"/>';

          if (xml.contains('<sheetViews>')) {
            xml = xml.replaceFirstMapped(
              RegExp(r'<sheetView([^>]*?)/>'),
                  (m) => '<sheetView${m[1]}>$paneXml</sheetView>',
            );
          } else {
            final freezeXml =
                '<sheetViews><sheetView tabSelected="1" workbookViewId="0">'
                '$paneXml</sheetView></sheetViews>';
            xml = xml.replaceFirst('<sheetData', '$freezeXml<sheetData');
          }
        }

        final encoded = utf8.encode(xml);
        newArchive.addFile(ArchiveFile(file.name, encoded.length, encoded));

      } else if (file.name == 'xl/workbook.xml' &&
          file.isFile &&
          autoFilterRef != null &&
          sheetName != null) {
        var wbXml = utf8.decode(file.content as List<int>);

        if (!wbXml.contains('_FilterDatabase')) {
          // Convert e.g. "B2:E52" → "$B$2:$E$52" as required by OOXML definedNames
          final absRef = autoFilterRef.replaceAllMapped(
            RegExp(r'([A-Z]+)(\d+)'),
                (m) => '\$${m[1]}\$${m[2]}',
          );
          final definedNameContent =
              '<definedName name="_xlnm._FilterDatabase" '
              'localSheetId="$sheetIndex" hidden="1">'
              '&apos;$sheetName&apos;!$absRef'
              '</definedName>';

          if (wbXml.contains('<definedNames/>')) {
            wbXml = wbXml.replaceFirst(
              '<definedNames/>',
              '<definedNames>$definedNameContent</definedNames>',
            );
          } else if (wbXml.contains('<definedNames>')) {
            wbXml = wbXml.replaceFirst(
              '<definedNames>',
              '<definedNames>$definedNameContent',
            );
          } else {
            wbXml = wbXml.replaceFirst(
              '</workbook>',
              '<definedNames>$definedNameContent</definedNames></workbook>',
            );
          }
        }

        final encoded = utf8.encode(wbXml);
        newArchive.addFile(ArchiveFile(file.name, encoded.length, encoded));

      } else {
        newArchive.addFile(file);
      }
    }

    return ZipEncoder().encode(newArchive)!;
  }

  static String _colLetter(int col) {
    var result = '';
    var n = col + 1;
    while (n > 0) {
      n--;
      result = String.fromCharCode(65 + (n % 26)) + result;
      n ~/= 26;
    }
    return result;
  }

  static String _buildFilterColumnsXml(Map<int, FilterType> filterTypes) {
    final buffer = StringBuffer();
    for (final entry in filterTypes.entries) {
      final c = entry.key;
      switch (entry.value) {
        case FilterType.boolean:
          buffer.write(
            '<filterColumn colId="$c">'
                '<filters><filter val="1"/><filter val="0"/></filters>'
                '</filterColumn>',
          );
        case FilterType.number:
          buffer.write(
            '<filterColumn colId="$c">'
                '<customFilters and="0">'
                '<customFilter operator="greaterThanOrEqual" val=""/>'
                '</customFilters>'
                '</filterColumn>',
          );
        case FilterType.date:
        case FilterType.text:
          buffer.write('<filterColumn colId="$c"><filters/></filterColumn>');
        case FilterType.none:
          break;
      }
    }
    return buffer.toString();
  }
}