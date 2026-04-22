import 'dart:convert';
import 'package:archive/archive.dart';
import 'package:excel/excel.dart';
import 'package:excel_filter_table/excel_filter_table.dart';
import 'package:flutter_test/flutter_test.dart';

void main() {
  // ─────────────────────────────────────────────
  // ExcelTableBuilder
  // ─────────────────────────────────────────────

  group('ExcelTableBuilder', () {
    test('returns correct range with default config', () {
      final sheet = Excel.createExcel()['Sheet1'];
      final range = sheet.buildTable(
        headers: ['Name', 'Age', 'Active'],
        rows: [
          [TextCellValue('Mario'), IntCellValue(30), BoolCellValue(true)],
          [TextCellValue('Laura'), IntCellValue(25), BoolCellValue(false)],
        ],
      );

      expect(range.start.rowIndex, 0);
      expect(range.start.columnIndex, 0);
      expect(range.end.rowIndex, 2);
      expect(range.end.columnIndex, 2);
    });

    test('respects startRow and startCol offsets', () {
      final sheet = Excel.createExcel()['Sheet1'];
      final range = sheet.buildTable(
        headers: ['Name', 'Age'],
        rows: [
          [TextCellValue('Mario'), IntCellValue(30)],
        ],
        config: const TableConfig(startRow: 2, startCol: 3),
      );

      expect(range.start.rowIndex, 2);
      expect(range.start.columnIndex, 3);
      expect(range.end.rowIndex, 3);
      expect(range.end.columnIndex, 4);
    });

    test('writes header values correctly', () {
      final sheet = Excel.createExcel()['Sheet1'];
      sheet.buildTable(
        headers: ['Name', 'Age', 'Active'],
        rows: [],
      );

      final cell0 = sheet.cell(CellIndex.indexByColumnRow(columnIndex: 0, rowIndex: 0));
      final cell2 = sheet.cell(CellIndex.indexByColumnRow(columnIndex: 2, rowIndex: 0));

      expect(cell0.value, isA<TextCellValue>());
      expect((cell0.value as TextCellValue).value.toString(), 'Name');
      expect((cell2.value as TextCellValue).value.toString(), 'Active');
    });

    test('writes body values correctly', () {
      final sheet = Excel.createExcel()['Sheet1'];
      sheet.buildTable(
        headers: ['Name', 'Age', 'Active'],
        rows: [
          [TextCellValue('Mario'), IntCellValue(30), BoolCellValue(true)],
        ],
      );

      final nameCell   = sheet.cell(CellIndex.indexByColumnRow(columnIndex: 0, rowIndex: 1));
      final ageCell    = sheet.cell(CellIndex.indexByColumnRow(columnIndex: 1, rowIndex: 1));
      final activeCell = sheet.cell(CellIndex.indexByColumnRow(columnIndex: 2, rowIndex: 1));

      expect((nameCell.value as TextCellValue).value.toString(), 'Mario');
      expect((ageCell.value as IntCellValue).value, 30);
      expect((activeCell.value as BoolCellValue).value, true);
    });

    test('handles DateCellValue without throwing', () {
      final sheet = Excel.createExcel()['Sheet1'];

      expect(
            () => sheet.buildTable(
          headers: ['Name', 'Hired on'],
          rows: [
            [
              TextCellValue('Mario'),
              DateCellValue(year: 2020, month: 1, day: 15),
            ],
          ],
        ),
        returnsNormally,
      );
    });

    test('handles DateTimeCellValue without throwing', () {
      final sheet = Excel.createExcel()['Sheet1'];

      expect(
            () => sheet.buildTable(
          headers: ['Name', 'Timestamp'],
          rows: [
            [
              TextCellValue('Mario'),
              DateTimeCellValue(
                year: 2020, month: 1, day: 15,
                hour: 10, minute: 30, second: 0,
              ),
            ],
          ],
        ),
        returnsNormally,
      );
    });

    test('handles rows shorter than headers without throwing', () {
      final sheet = Excel.createExcel()['Sheet1'];

      expect(
            () => sheet.buildTable(
          headers: ['Name', 'Age', 'Active'],
          rows: [
            [TextCellValue('Mario')], // only 1 of 3 columns
          ],
        ),
        returnsNormally,
      );
    });

    test('handles empty rows without throwing', () {
      final sheet = Excel.createExcel()['Sheet1'];

      expect(
            () => sheet.buildTable(headers: ['Name', 'Age'], rows: []),
        returnsNormally,
      );
    });
  });

  // ─────────────────────────────────────────────
  // ExcelPostProcessor.buildAutoFilterRef
  // ─────────────────────────────────────────────

  group('ExcelPostProcessor.buildAutoFilterRef', () {
    test('returns correct ref with default config', () {
      final sheet = Excel.createExcel()['Sheet1'];
      final range = sheet.buildTable(
        headers: ['Name', 'Age', 'Active', 'Hired on'],
        rows: [
          [TextCellValue('Mario'), IntCellValue(30), BoolCellValue(true), DateCellValue(year: 2020, month: 1, day: 1)],
          [TextCellValue('Laura'), IntCellValue(25), BoolCellValue(false), DateCellValue(year: 2021, month: 6, day: 1)],
        ],
      );

      expect(ExcelPostProcessor.buildAutoFilterRef(range), 'A1:D3');
    });

    test('returns correct ref with startRow and startCol offset', () {
      final sheet = Excel.createExcel()['Sheet1'];
      final range = sheet.buildTable(
        headers: ['Name', 'Age'],
        rows: [
          [TextCellValue('Mario'), IntCellValue(30)],
          [TextCellValue('Laura'), IntCellValue(25)],
        ],
        config: const TableConfig(startRow: 1, startCol: 1),
      );

      expect(ExcelPostProcessor.buildAutoFilterRef(range), 'B2:C4');
    });

    test('handles single column correctly', () {
      final sheet = Excel.createExcel()['Sheet1'];
      final range = sheet.buildTable(
        headers: ['Name'],
        rows: [
          [TextCellValue('Mario')],
        ],
      );

      expect(ExcelPostProcessor.buildAutoFilterRef(range), 'A1:A2');
    });
  });

  // ─────────────────────────────────────────────
  // ExcelPostProcessor.process
  // ─────────────────────────────────────────────

  group('ExcelPostProcessor.process', () {
    late List<int> rawBytes;
    late CellRange range;

    setUp(() {
      final ex = Excel.createExcel();
      ex.delete('Sheet1');
      final sheet = ex['Employees'];
      ex.setDefaultSheet('Employees');

      range = sheet.buildTable(
        headers: ['Name', 'Age', 'Active', 'Hired on'],
        rows: [
          [TextCellValue('Mario'), IntCellValue(30), BoolCellValue(true), DateCellValue(year: 2020, month: 1, day: 1)],
          [TextCellValue('Laura'), IntCellValue(25), BoolCellValue(false), DateCellValue(year: 2021, month: 6, day: 1)],
        ],
      );

      rawBytes = ex.save()!;
    });

    test('injects <autoFilter> tag into sheet XML', () {
      final ref = ExcelPostProcessor.buildAutoFilterRef(range);
      final finalBytes = ExcelPostProcessor.process(
        xlsxBytes: rawBytes,
        autoFilterRef: ref,
        sheetName: 'Employees',
      );

      final xml = _readSheetXml(finalBytes);
      expect(xml, contains('<autoFilter'));
      expect(xml, contains(ref));
    });

    test('injects _FilterDatabase definedName into workbook XML', () {
      final ref = ExcelPostProcessor.buildAutoFilterRef(range);
      final finalBytes = ExcelPostProcessor.process(
        xlsxBytes: rawBytes,
        autoFilterRef: ref,
        sheetName: 'Employees',
      );

      final wbXml = _readWorkbookXml(finalBytes);
      expect(wbXml, contains('_xlnm._FilterDatabase'));
      expect(wbXml, contains('Employees'));
    });

    test('injects freeze pane into sheet XML', () {
      final finalBytes = ExcelPostProcessor.process(
        xlsxBytes: rawBytes,
        freezeRow: 1,
      );

      final xml = _readSheetXml(finalBytes);
      expect(xml, contains('state="frozen"'));
    });

    test('does not inject autoFilter when autoFilterRef is null', () {
      final finalBytes = ExcelPostProcessor.process(xlsxBytes: rawBytes);

      final xml = _readSheetXml(finalBytes);
      expect(xml, isNot(contains('<autoFilter')));
    });

    test('does not inject freeze pane when freezeRow is null', () {
      final finalBytes = ExcelPostProcessor.process(xlsxBytes: rawBytes);

      final xml = _readSheetXml(finalBytes);
      expect(xml, isNot(contains('state="frozen"')));
    });

    test('produces a valid ZIP archive', () {
      final ref = ExcelPostProcessor.buildAutoFilterRef(range);
      final finalBytes = ExcelPostProcessor.process(
        xlsxBytes: rawBytes,
        autoFilterRef: ref,
        sheetName: 'Employees',
        freezeRow: 1,
        filterTypes: {
          0: FilterType.text,
          1: FilterType.number,
          2: FilterType.boolean,
          3: FilterType.date,
        },
      );

      expect(() => ZipDecoder().decodeBytes(finalBytes), returnsNormally);
    });
  });
}

// ─────────────────────────────────────────────
// Helpers
// ─────────────────────────────────────────────

String _readSheetXml(List<int> bytes, {int sheetIndex = 0}) {
  final archive = ZipDecoder().decodeBytes(bytes);
  final file = archive.findFile('xl/worksheets/sheet${sheetIndex + 1}.xml')!;
  return utf8.decode(file.content as List<int>);
}

String _readWorkbookXml(List<int> bytes) {
  final archive = ZipDecoder().decodeBytes(bytes);
  final file = archive.findFile('xl/workbook.xml')!;
  return utf8.decode(file.content as List<int>);
}
