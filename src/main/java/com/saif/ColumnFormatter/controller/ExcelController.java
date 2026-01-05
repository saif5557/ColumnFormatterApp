package com.saif.ColumnFormatter.controller;

import com.saif.ColumnFormatter.service.ExcelService;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.core.io.ByteArrayResource;
import org.springframework.core.io.Resource;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.stereotype.Controller;
import org.springframework.ui.Model;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.util.List;
import java.util.Map;

@Controller
public class ExcelController {
    @Autowired
    private ExcelService excelService;

    @GetMapping("/")
    public String index() {
        return "index";
    }

    @PostMapping("/upload")
    @ResponseBody
    public ResponseEntity<?> uploadFile(@RequestParam("file") MultipartFile file) {
        try {
            List<String> columns = excelService.getColumns(file);
            return ResponseEntity.ok(Map.of("columns", columns));
        } catch (Exception e) {
            return ResponseEntity.badRequest().body(Map.of("error", e.getMessage()));
        }
    }

    @PostMapping("/format")
    @ResponseBody
    public ResponseEntity<?> formatData(
            @RequestParam("file") MultipartFile file,
            @RequestParam("column") String columnName) {
        try {
            Map<String, Object> result = excelService.formatMeterNumbers(file, columnName);
            return ResponseEntity.ok(result);
        } catch (Exception e) {
            return ResponseEntity.badRequest().body(Map.of("error", e.getMessage()));
        }
    }

    @PostMapping("/download/excel")
    public ResponseEntity<Resource> downloadExcel(
            @RequestParam("file") MultipartFile file,
            @RequestParam("column") String columnName) {
        try {
            byte[] excelBytes = excelService.generateExcelOutput(file, columnName);
            ByteArrayResource resource = new ByteArrayResource(excelBytes);

            return ResponseEntity.ok()
                    .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=formatted_meters.xlsx")
                    .contentType(MediaType.APPLICATION_OCTET_STREAM)
                    .body(resource);
        } catch (Exception e) {
            return ResponseEntity.badRequest().build();
        }
    }

    @PostMapping("/download/text")
    public ResponseEntity<Resource> downloadText(
            @RequestParam("file") MultipartFile file,
            @RequestParam("column") String columnName) {
        try {
            String textContent = excelService.generateTextOutput(file, columnName);
            ByteArrayResource resource = new ByteArrayResource(textContent.getBytes());

            return ResponseEntity.ok()
                    .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=formatted_meters.txt")
                    .contentType(MediaType.TEXT_PLAIN)
                    .body(resource);
        } catch (Exception e) {
            return ResponseEntity.badRequest().build();
        }
    }

    @PostMapping("/format-text")
    @ResponseBody
    public ResponseEntity<?> formatText(@RequestBody com.saif.ColumnFormatter.dto.TextInputRequest request) {
        try {
            Map<String, Object> result = excelService.formatTextData(request.getText());
            return ResponseEntity.ok(result);
        } catch (Exception e) {
            return ResponseEntity.badRequest().body(Map.of("error", e.getMessage()));
        }
    }

    @PostMapping("/download/excel-text")
    public ResponseEntity<Resource> downloadExcelFromText(
            @RequestBody com.saif.ColumnFormatter.dto.TextInputRequest request) {
        try {
            byte[] excelBytes = excelService.generateExcelOutputFromText(request.getText());
            ByteArrayResource resource = new ByteArrayResource(excelBytes);

            return ResponseEntity.ok()
                    .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=formatted_meters.xlsx")
                    .contentType(MediaType.APPLICATION_OCTET_STREAM)
                    .body(resource);
        } catch (Exception e) {
            return ResponseEntity.badRequest().build();
        }
    }

    @PostMapping("/download/text-text")
    public ResponseEntity<Resource> downloadTextFromText(
            @RequestBody com.saif.ColumnFormatter.dto.TextInputRequest request) {
        try {
            String textContent = excelService.generateTextOutputFromText(request.getText());
            ByteArrayResource resource = new ByteArrayResource(textContent.getBytes());

            return ResponseEntity.ok()
                    .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=formatted_meters.txt")
                    .contentType(MediaType.TEXT_PLAIN)
                    .body(resource);
        } catch (Exception e) {
            return ResponseEntity.badRequest().build();
        }
    }

}
