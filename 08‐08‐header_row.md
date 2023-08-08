import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.springframework.web.multipart.MultipartFile;

import java.io.*;
import java.util.Objects;

public class ExcelUploadService {

    public String upload(MultipartFile file, Integer numberOfSheet, Integer columnNumber, Object search) throws IOException {
        try (InputStream inputStream = file.getInputStream();
             Workbook workbook = WorkbookFactory.create(inputStream)) {

            FormulaEvaluator evaluator = workbook.getCreationHelper().createFormulaEvaluator();

            if (numberOfSheet == null || numberOfSheet < 0) {
                numberOfSheet = workbook.getNumberOfSheets();
            }

            SXSSFWorkbook sxssfWorkbook = new SXSSFWorkbook(100); // Set the flush window size

            for (int i = 0; i < numberOfSheet; i++) {
                Sheet sheet = workbook.getSheetAt(i);
                sheet.setAutoFilter(CellRangeAddress.valueOf("A1:AL1"));
                // Create a new SXSSF sheet
                Sheet sxssfSheet = sxssfWorkbook.createSheet(sheet.getSheetName());

                DataFormatter dataFormatter = new DataFormatter();

                int rowIdx = 0; // Track the row index for the SXSSF sheet

                // Create and add the header row
                Row headerRow = sxssfSheet.createRow(rowIdx++);
                for (Cell originalCell : sheet.getRow(0)) {
                    Cell sxssfCell = headerRow.createCell(originalCell.getColumnIndex(), originalCell.getCellType());
                    sxssfCell.setCellStyle(originalCell.getCellStyle());
                    sxssfCell.setCellValue(dataFormatter.formatCellValue(originalCell));
                }

                // Iterate through each row of the sheet (skipping the header row)
                for (int rowIndex = 1; rowIndex <= sheet.getLastRowNum(); rowIndex++) {
                    Row row = sheet.getRow(rowIndex);
                    if (row == null) continue; // Skip null rows

                    // Check if the cell is of numeric type
                    Cell cell = row.getCell(columnNumber);
                    if (cell != null) {
                        CellType cellType = evaluator.evaluateFormulaCell(cell);
                        String cellValue;
                        if (cellType == CellType.NUMERIC) {
                            double numericCellValue = cell.getNumericCellValue();
                            cellValue = String.valueOf(numericCellValue);
                        } else {
                            // If not numeric, get the cell value as string
                            cellValue = dataFormatter.formatCellValue(cell);
                        }

                        // Compare cell value with the search parameter
                        if (cellValue.equals(String.valueOf(search))) {
                            // Create a new row in the SXSSF sheet only if the original row is not null
                            Row sxssfRow = sxssfSheet.createRow(rowIdx++);
                            sxssfRow.setHeight(row.getHeight());
                            for (Cell originalCell : row) {
                                Cell sxssfCell = sxssfRow.createCell(originalCell.getColumnIndex(), originalCell.getCellType());
                                sxssfCell.setCellStyle(originalCell.getCellStyle());
                                switch (originalCell.getCellType()) {
                                    case STRING:
                                        sxssfCell.setCellValue(originalCell.getStringCellValue());
                                        break;
                                    case NUMERIC:
                                        sxssfCell.setCellValue(originalCell.getNumericCellValue());
                                        break;
                                    case BOOLEAN:
                                        sxssfCell.setCellValue(originalCell.getBooleanCellValue());
                                        break;
                                    // Handle other cell types as needed
                                    default:
                                        break;
                                }
                            }
                        }
                    }
                }
            }

            try (OutputStream outputStream = new FileOutputStream("C:\\Users\\Raman\\Desktop\\DEMO\\newreport1.xlsx")) {
                sxssfWorkbook.write(outputStream);
            }

            // Write the result to the output stream (optional)
            return "Upload successful!";
        }
    }

    // Add any other methods or code as needed
}
