package com.saif.ColumnFormatter.service;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.*;

@Service
public class ExcelService {
    public List<String> getColumns(MultipartFile file) throws IOException {
        List<String> columns = new ArrayList<>();

        try (InputStream is = file.getInputStream();
             Workbook workbook = new XSSFWorkbook(is)) {

            Sheet sheet = workbook.getSheetAt(0);
            Row headerRow = sheet.getRow(0);

            if (headerRow != null) {
                for (Cell cell : headerRow) {
                    String columnName = getCellValueAsString(cell);
                    if (columnName != null && !columnName.trim().isEmpty()) {
                        columns.add(columnName.trim());
                    }
                }
            }
        }

        return columns;
    }

    public Map<String, Object> formatMeterNumbers(MultipartFile file, String columnName) throws IOException {
        List<String> meterNumbers = readMeterNumbers(file, columnName);
        String formatted = formatWithQuotes(meterNumbers);

        Map<String, Object> result = new HashMap<>();
        result.put("total", meterNumbers.size());
        result.put("formatted", formatted);
        result.put("preview", meterNumbers.subList(0, Math.min(10, meterNumbers.size())));

        return result;
    }

    public List<String> readMeterNumbers(MultipartFile file, String columnName) throws IOException {
        List<String> meterNumbers = new ArrayList<>();

        try (InputStream is = file.getInputStream();
             Workbook workbook = new XSSFWorkbook(is)) {

            Sheet sheet = workbook.getSheetAt(0);
            Row headerRow = sheet.getRow(0);

            int columnIndex = findColumnIndex(headerRow, columnName);

            if (columnIndex == -1) {
                throw new IOException("Column '" + columnName + "' not found");
            }

            for (int i = 1; i <= sheet.getLastRowNum(); i++) {
                Row row = sheet.getRow(i);
                if (row != null) {
                    Cell cell = row.getCell(columnIndex);
                    String value = getCellValueAsString(cell);

                    if (value != null && !value.trim().isEmpty()) {
                        meterNumbers.add(value.trim());
                    }
                }
            }
        }

        return meterNumbers;
    }

    public byte[] generateExcelOutput(MultipartFile file, String columnName) throws IOException {
        List<String> meterNumbers = readMeterNumbers(file, columnName);
        String formatted = formatWithQuotes(meterNumbers);

        try (Workbook workbook = new XSSFWorkbook();
             ByteArrayOutputStream out = new ByteArrayOutputStream()) {

            // Sheet 1: Individual data
            Sheet dataSheet = workbook.createSheet("Formatted_Data");
            createHeaderRow(workbook, dataSheet, new String[]{"Original_Meter_Number", "Formatted_Meter_Number"});

            for (int i = 0; i < meterNumbers.size(); i++) {
                Row row = dataSheet.createRow(i + 1);
                row.createCell(0).setCellValue(meterNumbers.get(i));
                row.createCell(1).setCellValue("'" + meterNumbers.get(i) + "'");
            }

            dataSheet.autoSizeColumn(0);
            dataSheet.autoSizeColumn(1);

            // Sheet 2: Comma-separated output
            Sheet outputSheet = workbook.createSheet("Comma_Separated_Output");
            createHeaderRow(workbook, outputSheet, new String[]{"All Meter Numbers (Comma Separated)"});

            int maxLength = 32000;
            int startIndex = 0;
            int rowIndex = 1;

            while (startIndex < formatted.length()) {
                int endIndex = Math.min(startIndex + maxLength, formatted.length());

                if (endIndex < formatted.length()) {
                    int lastComma = formatted.lastIndexOf(',', endIndex);
                    if (lastComma > startIndex) {
                        endIndex = lastComma + 1;
                    }
                }

                String chunk = formatted.substring(startIndex, endIndex).trim();
                Row outputRow = outputSheet.createRow(rowIndex++);
                outputRow.createCell(0).setCellValue(chunk);

                startIndex = endIndex;
            }

            outputSheet.setColumnWidth(0, 20000);

            workbook.write(out);
            return out.toByteArray();
        }
    }

    public String generateTextOutput(MultipartFile file, String columnName) throws IOException {
        List<String> meterNumbers = readMeterNumbers(file, columnName);
        return formatWithQuotes(meterNumbers);
    }

    private String formatWithQuotes(List<String> meterNumbers) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < meterNumbers.size(); i++) {
            sb.append("'").append(meterNumbers.get(i)).append("'");
            if (i < meterNumbers.size() - 1) {
                sb.append(", ");
            }
        }
        return sb.toString();
    }

    private int findColumnIndex(Row headerRow, String columnName) {
        for (int i = 0; i < headerRow.getLastCellNum(); i++) {
            Cell cell = headerRow.getCell(i);
            String cellValue = getCellValueAsString(cell);
            if (cellValue != null && cellValue.trim().equalsIgnoreCase(columnName.trim())) {
                return i;
            }
        }
        return -1;
    }

    private String getCellValueAsString(Cell cell) {
        if (cell == null) return "";

        switch (cell.getCellType()) {
            case STRING:
                return cell.getStringCellValue();
            case NUMERIC:
                double numValue = cell.getNumericCellValue();
                if (numValue == (long) numValue) {
                    return String.valueOf((long) numValue);
                }
                return String.valueOf(numValue);
            case BOOLEAN:
                return String.valueOf(cell.getBooleanCellValue());
            case FORMULA:
                return cell.getCellFormula();
            default:
                return "";
        }
    }

    private void createHeaderRow(Workbook workbook, Sheet sheet, String[] headers) {
        Row headerRow = sheet.createRow(0);
        CellStyle headerStyle = workbook.createCellStyle();
        Font headerFont = workbook.createFont();
        headerFont.setBold(true);
        headerStyle.setFont(headerFont);

        for (int i = 0; i < headers.length; i++) {
            Cell cell = headerRow.createCell(i);
            cell.setCellValue(headers[i]);
            cell.setCellStyle(headerStyle);
        }
    }
}
