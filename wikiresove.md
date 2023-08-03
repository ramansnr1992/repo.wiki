  public String upload(MultipartFile file, Integer numberOfSheet, Integer columnNumber, Object search) throws IOException, OpenXML4JException, SAXException, ParserConfigurationException {
        try (InputStream inputStream = file.getInputStream()) {
            OPCPackage opcPackage = OPCPackage.open(inputStream);
            XSSFReader xssfReader = new XSSFReader(opcPackage);
            SharedStringsTable sharedStringsTable = xssfReader.getSharedStringsTable();

            if (numberOfSheet == null || numberOfSheet < 0) {
                numberOfSheet = countSheetsInWorkbook(xssfReader);
            }

            // Create the filter logic and set up the event handler
            MySheetContentsHandler sheetContentsHandler = new MySheetContentsHandler(columnNumber, search);

            XMLReader xmlReader = SAXHelper.newXMLReader();
            xmlReader.setContentHandler(new XSSFSheetXMLHandler(xssfReader.getStylesTable(), sharedStringsTable, sheetContentsHandler, false));

            // Process the sheets concurrently using CompletableFuture
            CompletableFuture<?>[] futures = new CompletableFuture[numberOfSheet];
            for (int i = 0; i < numberOfSheet; i++) {
                InputStream sheetInputStream = xssfReader.getSheet("rId" + (i + 1));
                InputSource sheetSource = new InputSource(sheetInputStream);
                XSSFSheet currentSheet = (XSSFSheet) getSheet(xssfReader, "rId" + (i + 1));
                sheetContentsHandler.setSheet(currentSheet); // Set the current sheet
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

    private Sheet getSheet(XSSFReader xssfReader, String sheetId) throws IOException, SAXException, InvalidFormatException {
        InputStream sheetInputStream = xssfReader.getSheet(sheetId);
        Workbook workbook = new XSSFWorkbook(sheetInputStream);
        sheetInputStream.close();
        return workbook.getSheetAt(0);
    }

    private static class MySheetContentsHandler implements XSSFSheetXMLHandler.SheetContentsHandler {
        private int columnNumber;
        private Object search;
        private DataFormatter dataFormatter;
        private FormulaEvaluator evaluator;
        private XSSFRow currentRow;
        private XSSFSheet currentSheet; // Add currentSheet variable
        private boolean isHeaderRow;

        public MySheetContentsHandler(int columnNumber, Object search) {
            this.columnNumber = columnNumber;
            this.search = search;
            this.dataFormatter = new DataFormatter();
            this.evaluator = null; // Initialize this based on need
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
                if (currentSheet == null) {
                    // Avoid NPE by checking if currentSheet is null
                    return;
                }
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

        // Add the following method to set the current sheet
        public void setSheet(XSSFSheet sheet) {
            this.currentSheet = sheet;
        }
    }
