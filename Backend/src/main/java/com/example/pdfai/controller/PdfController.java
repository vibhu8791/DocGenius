package com.example.pdfai.controller;

import com.example.pdfai.service.PdfService;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

@RestController
@RequestMapping("/api/pdf")
@CrossOrigin(exposedHeaders = HttpHeaders.CONTENT_DISPOSITION)
public class PdfController {

    @Autowired
    private PdfService pdfService;

    @GetMapping("/health")
    public ResponseEntity<String> health() {
        return ResponseEntity.ok()
                .contentType(MediaType.APPLICATION_JSON)
                .body("{\"status\":\"ok\"}");
    }

    @PostMapping("/jpg-to-pdf")
    public ResponseEntity<byte[]> jpgToPdf(@RequestParam("files") MultipartFile[] files) {
        byte[] pdfBytes = pdfService.convertJpgToPdf(files);
        return createPdfResponse(pdfBytes, "converted.pdf");
    }

    @PostMapping("/merge")
    public ResponseEntity<byte[]> mergePdf(@RequestParam("files") MultipartFile[] files) {
        byte[] pdfBytes = pdfService.mergePdf(files);
        return createPdfResponse(pdfBytes, "merged.pdf");
    }

    @PostMapping("/split")
    public ResponseEntity<byte[]> splitPdf(
            @RequestParam("file") MultipartFile file,
            @RequestParam(value = "pages", required = false) String pages) {
        byte[] pdfBytes = pdfService.splitPdf(file, pages);
        return createPdfResponse(pdfBytes, "split.pdf");
    }

    @PostMapping("/compress")
    public ResponseEntity<byte[]> compressPdf(@RequestParam("file") MultipartFile file) {
        byte[] pdfBytes = pdfService.compressPdf(file);
        return createPdfResponse(pdfBytes, "compressed.pdf");
    }

    @PostMapping("/compress-image")
    public ResponseEntity<?> compressImage(@RequestParam("file") MultipartFile file) {
        byte[] imageBytes = pdfService.compressImage(file);
        String original = file.getOriginalFilename();
        String baseName = "compressed";
        if (original != null && !original.isBlank()) {
            int dot = original.lastIndexOf('.');
            baseName = (dot > 0 ? original.substring(0, dot) : original).replaceAll("[^a-zA-Z0-9._-]", "_");
        }
        return createFileResponse(imageBytes, "compressed_" + baseName + ".jpg", MediaType.IMAGE_JPEG);
    }

    @PostMapping("/summarize")
    public ResponseEntity<byte[]> summarizePdf(@RequestParam("file") MultipartFile file) {
        byte[] pdfBytes = pdfService.summarizePdfToPdf(file);
        return createPdfResponse(pdfBytes, "summary.pdf");
    }

    @PostMapping("/summarize-text")
    public ResponseEntity<String> summarizePdfText(@RequestParam("file") MultipartFile file) {
        String summary = pdfService.summarizePdf(file);
        return ResponseEntity.ok(summary);
    }

    @PostMapping("/summarize-details")
    public ResponseEntity<java.util.Map<String, Object>> summarizePdfDetails(@RequestParam("file") MultipartFile file) {
        java.util.Map<String, Object> details = pdfService.summarizePdfDetails(file);
        return ResponseEntity.ok(details);
    }

    @PostMapping("/word-to-pdf")
    public ResponseEntity<byte[]> wordToPdf(@RequestParam("file") MultipartFile file) {
        byte[] pdfBytes = pdfService.convertWordToPdf(file);
        return createPdfResponse(pdfBytes, "converted.pdf");
    }

    @PostMapping("/pdf-to-word")
    public ResponseEntity<?> pdfToWord(@RequestParam("file") MultipartFile file) {
        byte[] wordBytes = pdfService.convertPdfToWord(file);
        return createFileResponse(wordBytes, "converted.docx",
                MediaType.parseMediaType("application/vnd.openxmlformats-officedocument.wordprocessingml.document"));
    }

    @PostMapping("/pdf-to-jpg")
    public ResponseEntity<?> pdfToJpg(@RequestParam("file") MultipartFile file) {
        byte[] zipBytes = pdfService.convertPdfToJpg(file);
        return createFileResponse(zipBytes, "images.zip", MediaType.parseMediaType("application/zip"));
    }

    @PostMapping("/pdf-to-ppt")
    public ResponseEntity<?> pdfToPpt(@RequestParam("file") MultipartFile file) {
        byte[] pptBytes = pdfService.convertPdfToPpt(file);
        return createFileResponse(pptBytes, "converted.pptx",
                MediaType.parseMediaType("application/vnd.openxmlformats-officedocument.presentationml.presentation"));
    }

    @PostMapping("/pdf-to-excel")
    public ResponseEntity<?> pdfToExcel(@RequestParam("file") MultipartFile file) {
        byte[] excelBytes = pdfService.convertPdfToExcel(file);
        return createFileResponse(excelBytes, "converted.xlsx",
                MediaType.parseMediaType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"));
    }

    @PostMapping("/excel-to-pdf")
    public ResponseEntity<byte[]> excelToPdf(@RequestParam("file") MultipartFile file) {
        byte[] pdfBytes = pdfService.convertExcelToPdf(file);
        return createPdfResponse(pdfBytes, "converted.pdf");
    }

    @PostMapping("/translate")
    public ResponseEntity<byte[]> translatePdf(
            @RequestParam("file") MultipartFile file,
            @RequestParam("fromLang") String fromLang,
            @RequestParam("toLang") String toLang) {
        byte[] pdfBytes = pdfService.translatePdf(file, fromLang, toLang);
        return createPdfResponse(pdfBytes, "translated.pdf");
    }

    @PostMapping("/html-to-pdf")
    public ResponseEntity<byte[]> htmlToPdf(
            @RequestParam("url") String url,
            @RequestParam("orientation") String orientation,
            @RequestParam("screenSize") String screenSize,
            @RequestParam("pageSize") String pageSize,
            @RequestParam("pageMargin") String pageMargin,
            @RequestParam("oneLongPage") boolean oneLongPage,
            @RequestParam(value = "previewUrl", required = false) String previewUrl) {
        byte[] pdfBytes = pdfService.convertUrlToPdf(url, orientation, screenSize, pageSize, pageMargin, oneLongPage, previewUrl);
        return createPdfResponse(pdfBytes, "website.pdf");
    }

    @PostMapping("/html-file-to-pdf")
    public ResponseEntity<byte[]> htmlFileToPdf(@RequestParam("file") MultipartFile file) {
        byte[] pdfBytes = pdfService.convertHtmlFileToPdf(file);
        return createPdfResponse(pdfBytes, "converted_html.pdf");
    }

    @PostMapping("/save-edit")
    public ResponseEntity<byte[]> saveEdit(
            @RequestParam("file") MultipartFile file,
            @RequestParam(value = "edits", required = false) String editsJson,
            @RequestParam(value = "overlays", required = false) MultipartFile[] overlays,
            @RequestParam(value = "overlayPages", required = false) String overlayPages) {
        byte[] pdfBytes = pdfService.applyEdits(file, editsJson, overlays, overlayPages);
        return createPdfResponse(pdfBytes, "edited.pdf");
    }

    private ResponseEntity<byte[]> createPdfResponse(byte[] bytes, String filename) {
        if (bytes == null || bytes.length == 0) {
            return ResponseEntity.internalServerError()
                    .contentType(MediaType.TEXT_PLAIN)
                    .body("Failed to process document. Please check that the uploaded file is valid.".getBytes(java.nio.charset.StandardCharsets.UTF_8));
        }
        return ResponseEntity.ok()
                .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"" + filename + "\"")
                .contentType(MediaType.APPLICATION_PDF)
                .contentLength(bytes.length)
                .body(bytes);
    }

    private ResponseEntity<?> createFileResponse(byte[] bytes, String filename, MediaType mediaType) {
        if (bytes == null || bytes.length == 0) {
            return ResponseEntity.internalServerError()
                    .contentType(MediaType.TEXT_PLAIN)
                    .body("Failed to process file. Please check that the uploaded file is valid.");
        }
        return ResponseEntity.ok()
                .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"" + filename + "\"")
                .contentType(mediaType)
                .contentLength(bytes.length)
                .body(bytes);
    }
}
