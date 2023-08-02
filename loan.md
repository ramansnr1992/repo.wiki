New

import org.apache.poi.openxml4j.exceptions.OpenXML4JException;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.eventusermodel.XSSFSheetXMLHandler;
import org.apache.poi.xssf.eventusermodel.XSSFReader;
import org.xml.sax.InputSource;
import org.xml.sax.SAXException;
import org.xml.sax.XMLReader;

import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.concurrent.CompletableFuture;
import java.util.concurrent.ExecutionException;

public class ExcelReader {
    private Workbook workbook; // Add the workbook field

    public String upload(MultipartFile file, Integer numberOfSheet, Integer columnNumber, Object search) throws IOException, OpenXML4JException, SAXException {
        try (InputStream inputStream = file.getInputStream()) {
            OPCPackage opcPackage = OPCPackage.open(inputStream);
            XSSFReader xssfReader = new XSSFReader(opcPackage);
            SharedStringsTable sharedStringsTable = xssfReader.getSharedStringsTable();

            // Create the workbook
            workbook = new XSSFWorkbook();

            if (numberOfSheet == null || numberOfSheet < 0) {
                numberOfSheet = countSheetsInWorkbook(xssfReader);
            }

            // Create the filter logic and set up the event handler
            MySheetContentsHandler sheetContentsHandler = new MySheetContentsHandler(columnNumber, search);
            // Set the workbook and evaluator for the sheetContentsHandler
            sheetContentsHandler.setWorkbook(workbook);
            sheetContentsHandler.setEvaluator(workbook.getCreationHelper().createFormulaEvaluator());

            XMLReader xmlReader = SAXHelper.newXMLReader();
            xmlReader.setContentHandler(new XSSFSheetXMLHandler(xssfReader.getStylesTable(), sharedStringsTable, sheetContentsHandler, false));

            // Process the sheets concurrently using CompletableFuture
            CompletableFuture<?>[] futures = new CompletableFuture[numberOfSheet];
            for (int i = 0; i < numberOfSheet; i++) {
                InputStream sheetInputStream = xssfReader.getSheet("rId" + (i + 1));
                InputSource sheetSource = new InputSource(sheetInputStream);
                futures[i] = CompletableFuture.runAsync(() -> {
                    try {
                        xmlReader.parse(sheetSource);
                    } catch (Exception e) {
                        e.printStackTrace();
                    } finally {
                        try {
                            sheetInputStream.close();
                        } catch (IOException e) {
                            e.printStackTrace();
                        }
                    }
                });
            }

            // Wait for all tasks to complete
            try {
                CompletableFuture.allOf(futures).get();
            } catch (InterruptedException | ExecutionException e) {
                e.printStackTrace();
            }

            opcPackage.close();
        }

        return "Upload successful!";
    }

    private int countSheetsInWorkbook(XSSFReader xssfReader) {
        int count = 0;
        try {
            XSSFReader.SheetIterator sheetIterator = (XSSFReader.SheetIterator) xssfReader.getSheetsData();
            while (sheetIterator.hasNext()) {
                sheetIterator.next();
                count++;
            }
        } catch (Exception e) {
            e.printStackTrace();
        }
        return count;
    }

    private static class MySheetContentsHandler implements XSSFSheetXMLHandler.SheetContentsHandler {
        private Workbook workbook;
        private int columnNumber;
        private Object search;
        private DataFormatter dataFormatter;
        private FormulaEvaluator evaluator;
        private XSSFRow currentRow;
        private boolean isHeaderRow;

        public MySheetContentsHandler(int columnNumber, Object search) {
            this(columnNumber, search, true); // Use the formula evaluator by default
        }

        public MySheetContentsHandler(int columnNumber, Object search, boolean useFormulaEvaluator) {
            this.columnNumber = columnNumber;
            this.search = search;
            this.dataFormatter = new DataFormatter();
            this.evaluator = useFormulaEvaluator ? workbook.getCreationHelper().createFormulaEvaluator() : null;
            this.isHeaderRow = true;
        }

        @Override
        public void startRow(int rowNum) {
            currentRow = null;
            isHeaderRow = rowNum == 0;
        }

        @Override
        public void endRow(int rowNum) {
            // Process the row here, and if it matches the search, hide the row
            if (currentRow != null && !isHeaderRow) {
                Cell cell = currentRow.getCell(columnNumber);
                if (cell != null) {
                    String cellValue = getCellValueAsString(cell);
                    String searchString = String.valueOf(search);
                    // Compare cell value with the search parameter
                    if (!cellValue.equals(searchString)) {
                        // Hide the row if it's not the header row (rowNum != 0)
                        currentRow.getCTRow().setHidden(true);
                    }
                }
            }
        }

        @Override
        public void cell(String cellReference, String formattedValue, XSSFComment comment) {
            if (currentRow == null) {
                currentRow = currentSheet.createRow(currentSheet.getLastRowNum() + 1);
            }

            // Process cell data here
            int columnIndex = (new CellReference(cellReference)).getCol();
            currentRow.createCell(columnIndex).setCellValue(formattedValue);
        }

        private String getCellValueAsString(Cell cell) {
            if (evaluator != null) {
                CellValue cellValue = evaluator.evaluate(cell);
                if (cellValue.getCellType() == CellType.NUMERIC) {
                    return dataFormatter.formatCellValue(cell, evaluator);
                }
            }
            return dataFormatter.formatCellValue(cell);
        }

        @Override
        public void headerFooter(String text, boolean isHeader, String tagName) {
            // Skip header and footer processing
        }

        // Add the following method to set the workbook
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        // Add the following method to set the evaluator
        public void setEvaluator(FormulaEvaluator evaluator) {
            this.evaluator = evaluator;
        }
    }

    public void writeWorkbookToFile(Workbook workbook, String filePath) throws IOException {
        try {
            FileOutputStream out = new FileOutputStream(filePath);
            workbook.write(out);
            out.close();
        } catch (Exception e) {
            e.printStackTrace();
        }
    }
}
