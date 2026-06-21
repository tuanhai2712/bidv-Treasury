package com.example.demo;

import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.http.HttpHeaders;
import org.springframework.http.HttpStatus;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.io.File;
import java.nio.file.Files;
import java.nio.file.StandardCopyOption;

@RestController
@RequestMapping("/api/file")
public class FileController {

    @Autowired
    private FileEncryptorService fileEncryptorService;

    @Autowired
    private ReportGeneratorService reportGeneratorService;

    @PostMapping("/encrypt")
    public ResponseEntity<?> encryptFile(@RequestParam("file") MultipartFile file) {
        try {
            // Lưu file tạm thời
            File tempFile = File.createTempFile("upload_", file.getOriginalFilename());
            Files.copy(file.getInputStream(), tempFile.toPath(), StandardCopyOption.REPLACE_EXISTING);

            // Mã hóa file ZIP
            File encryptedFile = fileEncryptorService.encryptFile(tempFile, "123456");

            // Trả file ZIP về client
            byte[] zipData = Files.readAllBytes(encryptedFile.toPath());

            return ResponseEntity.ok()
                    .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=protected.zip")
                    .body(zipData);
        } catch (Exception e) {
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("Lỗi: " + e.getMessage());
        }
    }

    /**
     * Nhận file HNX (.xlsx) gồm 2 sheet "HNX" + "HNX chi tiết", fill vào template
     * baocao.xlsx và rewire 2 chart trong template trỏ về data mới. Trả về file
     * baocao.xlsx đã fill.
     */
    @PostMapping("/create-report")
    public ResponseEntity<?> createReport(@RequestParam("file") MultipartFile file) {
        try {
            byte[] reportBytes = reportGeneratorService.fillReport(file.getInputStream());

            return ResponseEntity.ok()
                    .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=baocao.xlsx")
                    .header(HttpHeaders.CONTENT_TYPE,
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    .body(reportBytes);
        } catch (Exception e) {
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("Lỗi: " + e.getMessage());
        }
    }

    /** Endpoint phụ: tải template báo cáo gốc (chưa fill data) — dùng để debug/preview. */
    @GetMapping("/template")
    public ResponseEntity<?> getTemplate() {
        try {
            byte[] bytes = reportGeneratorService.loadTemplate();
            return ResponseEntity.ok()
                    .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=baocao_template.xlsx")
                    .header(HttpHeaders.CONTENT_TYPE,
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    .body(bytes);
        } catch (Exception e) {
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR).body("Lỗi: " + e.getMessage());
        }
    }
}
