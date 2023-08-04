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

                // Iterate through each row of the sheet
                for (Row row : sheet) {
                    // Create a new row in the SXSSF sheet
                    Row sxssfRow = sxssfSheet.createRow(rowIdx++);
                    sxssfRow.setHeight(row.getHeight());

                    // Iterate through each cell in the row
                    for (Cell originalCell : row) {
                        Cell sxssfCell = sxssfRow.createCell(originalCell.getColumnIndex(), originalCell.getCellType());
                        sxssfCell.setCellStyle(originalCell.getCellStyle());

                        // Get the cell value as string using DataFormatter
                        String cellValue = dataFormatter.formatCellValue(originalCell);

                        // Compare cell value with the search parameter
                        if (cellValue.equals(String.valueOf(search))) {
                            // Copy cell value to the new sheet only if it matches the search value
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
                        } else {
                            // If the cell value does not match the search value, still copy the original cell's value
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

            try (OutputStream outputStream = new FileOutputStream("C:\\Users\\Raman\\Desktop\\DEMO\\newreport1.xlsx")) {
                sxssfWorkbook.write(outputStream);
            }

            // Write the result to the output stream (optional)
            return "Upload successful!";
        }
    }
