import 'dart:io';

import 'package:excel/excel.dart';
import 'package:excel_filter_table/excel_filter_table.dart';

void main() {
  testLibrary();
}

void testLibrary() {
  final ex = Excel.createExcel();
  const String sheetName = 'Dipendenti';

  final sheet = ex[sheetName];
  ex.setDefaultSheet(sheetName);
  ex.delete('Sheet1');

  final tableConfig = TableConfig(
    startRow: 1,
    startCol: 1,
    columns: {
      0: const ColumnConfig(width: 25),   // colonna "Nome" → 25 caratteri
      1: const ColumnConfig(width: 8),    // colonna "Età"  → 8 caratteri
      2: const ColumnConfig(width: 10),   // colonna "Attivo"
      3: const ColumnConfig(width: 16),   // colonna "Assunto il"
    },
  );

  final range = sheet.buildTable(
    headers: ['Nome', 'Età', 'Attivo', 'Assunto il'],
    rows: [
      [TextCellValue('Mario'),  IntCellValue(30), BoolCellValue(true),  DateCellValue(year:2020,month:1,day:15)],
      [TextCellValue('Laura'),  IntCellValue(25), BoolCellValue(false), DateCellValue(year:2021,month:6,day:1)],
    ],
    config: tableConfig,
  );

  // Calcola il ref automaticamente dal range restituito
  final autoFilterRef = ExcelPostProcessor.buildAutoFilterRef(range);

  final rawBytes = ex.save()!;

  final finalBytes = ExcelPostProcessor.process(
    xlsxBytes: rawBytes,
    autoFilterRef: autoFilterRef,
    sheetName: sheetName,
    // freezeRow: tableConfig.startRow + 1,
    filterTypes: {
      0: FilterType.text,
      1: FilterType.number,
      2: FilterType.boolean,
      3: FilterType.date,
    },
  );

  final file = File("output.xlsx");
  final _ = file.writeAsBytesSync(finalBytes);
}