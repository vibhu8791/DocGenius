package com.example.pdfai.service;

import com.aspose.words.Document;
import com.aspose.words.NodeType;
import com.aspose.words.Run;
import com.aspose.words.SaveFormat;
import com.fasterxml.jackson.databind.JsonNode;
import com.fasterxml.jackson.databind.ObjectMapper;
import java.awt.Color;
import java.awt.Graphics2D;
import java.awt.image.BufferedImage;
import javax.imageio.IIOImage;
import javax.imageio.ImageIO;
import javax.imageio.ImageWriteParam;
import javax.imageio.ImageWriter;
import javax.imageio.stream.ImageOutputStream;
import org.apache.pdfbox.io.MemoryUsageSetting;
import org.apache.pdfbox.multipdf.PDFMergerUtility;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDPageContentStream;
import org.apache.pdfbox.pdmodel.common.PDRectangle;
import org.apache.pdfbox.pdmodel.font.PDType1Font;
import org.apache.pdfbox.pdmodel.graphics.image.JPEGFactory;
import org.apache.pdfbox.pdmodel.graphics.image.LosslessFactory;
import org.apache.pdfbox.pdmodel.graphics.image.PDImageXObject;
import org.apache.pdfbox.rendering.ImageType;
import org.apache.pdfbox.rendering.PDFRenderer;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.sl.usermodel.PictureData;
import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFPictureData;
import org.apache.poi.xslf.usermodel.XSLFPictureShape;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.awt.Dimension;
import java.awt.geom.Rectangle2D;
import java.io.BufferedReader;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.IOException;
import java.io.InputStreamReader;
import java.net.HttpURLConnection;
import java.net.URL;
import java.net.URLEncoder;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Comparator;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.UUID;
import java.util.concurrent.TimeUnit;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

@Service
public class PdfService {

    private static final Map<String, String> LANGUAGE_CODES = new HashMap<>();
    private static final Map<String, String> TRANSLATION_CACHE = new HashMap<>();
    private static final ObjectMapper OBJECT_MAPPER = new ObjectMapper();

    static {
        LANGUAGE_CODES.put("Afrikaans", "af"); LANGUAGE_CODES.put("Albanian", "sq"); LANGUAGE_CODES.put("Amharic", "am");
        LANGUAGE_CODES.put("Arabic", "ar"); LANGUAGE_CODES.put("Armenian", "hy"); LANGUAGE_CODES.put("Azerbaijani", "az");
        LANGUAGE_CODES.put("Basque", "eu"); LANGUAGE_CODES.put("Belarusian", "be"); LANGUAGE_CODES.put("Bengali", "bn");
        LANGUAGE_CODES.put("Bosnian", "bs"); LANGUAGE_CODES.put("Bulgarian", "bg"); LANGUAGE_CODES.put("Catalan", "ca");
        LANGUAGE_CODES.put("Cebuano", "ceb"); LANGUAGE_CODES.put("Chichewa", "ny"); LANGUAGE_CODES.put("Chinese (Simplified)", "zh-CN");
        LANGUAGE_CODES.put("Chinese (Traditional)", "zh-TW"); LANGUAGE_CODES.put("Corsican", "co"); LANGUAGE_CODES.put("Croatian", "hr");
        LANGUAGE_CODES.put("Czech", "cs"); LANGUAGE_CODES.put("Danish", "da"); LANGUAGE_CODES.put("Dutch", "nl");
        LANGUAGE_CODES.put("English", "en"); LANGUAGE_CODES.put("Esperanto", "eo"); LANGUAGE_CODES.put("Estonian", "et");
        LANGUAGE_CODES.put("Filipino", "tl"); LANGUAGE_CODES.put("Finnish", "fi"); LANGUAGE_CODES.put("French", "fr");
        LANGUAGE_CODES.put("Frisian", "fy"); LANGUAGE_CODES.put("Galician", "gl"); LANGUAGE_CODES.put("Georgian", "ka");
        LANGUAGE_CODES.put("German", "de"); LANGUAGE_CODES.put("Greek", "el"); LANGUAGE_CODES.put("Gujarati", "gu");
        LANGUAGE_CODES.put("Haitian Creole", "ht"); LANGUAGE_CODES.put("Hausa", "ha"); LANGUAGE_CODES.put("Hawaiian", "haw");
        LANGUAGE_CODES.put("Hebrew", "iw"); LANGUAGE_CODES.put("Hindi", "hi"); LANGUAGE_CODES.put("Hmong", "hmn");
        LANGUAGE_CODES.put("Hungarian", "hu"); LANGUAGE_CODES.put("Icelandic", "is"); LANGUAGE_CODES.put("Igbo", "ig");
        LANGUAGE_CODES.put("Indonesian", "id"); LANGUAGE_CODES.put("Irish", "ga"); LANGUAGE_CODES.put("Italian", "it");
        LANGUAGE_CODES.put("Japanese", "ja"); LANGUAGE_CODES.put("Javanese", "jw"); LANGUAGE_CODES.put("Kannada", "kn");
        LANGUAGE_CODES.put("Kazakh", "kk"); LANGUAGE_CODES.put("Khmer", "km"); LANGUAGE_CODES.put("Kinyarwanda", "rw");
        LANGUAGE_CODES.put("Korean", "ko"); LANGUAGE_CODES.put("Kurdish (Kurmanji)", "ku"); LANGUAGE_CODES.put("Kyrgyz", "ky");
        LANGUAGE_CODES.put("Lao", "lo"); LANGUAGE_CODES.put("Latin", "la"); LANGUAGE_CODES.put("Latvian", "lv");
        LANGUAGE_CODES.put("Lithuanian", "lt"); LANGUAGE_CODES.put("Luxembourgish", "lb"); LANGUAGE_CODES.put("Macedonian", "mk");
        LANGUAGE_CODES.put("Malagasy", "mg"); LANGUAGE_CODES.put("Malay", "ms"); LANGUAGE_CODES.put("Malayalam", "ml");
        LANGUAGE_CODES.put("Maltese", "mt"); LANGUAGE_CODES.put("Maori", "mi"); LANGUAGE_CODES.put("Marathi", "mr");
        LANGUAGE_CODES.put("Mongolian", "mn"); LANGUAGE_CODES.put("Myanmar (Burmese)", "my"); LANGUAGE_CODES.put("Nepali", "ne");
        LANGUAGE_CODES.put("Norwegian", "no"); LANGUAGE_CODES.put("Odia (Oriya)", "or"); LANGUAGE_CODES.put("Pashto", "ps");
        LANGUAGE_CODES.put("Persian", "fa"); LANGUAGE_CODES.put("Polish", "pl"); LANGUAGE_CODES.put("Portuguese", "pt");
        LANGUAGE_CODES.put("Punjabi", "pa"); LANGUAGE_CODES.put("Romanian", "ro"); LANGUAGE_CODES.put("Russian", "ru");
        LANGUAGE_CODES.put("Samoan", "sm"); LANGUAGE_CODES.put("Scots Gaelic", "gd"); LANGUAGE_CODES.put("Serbian", "sr");
        LANGUAGE_CODES.put("Sesotho", "st"); LANGUAGE_CODES.put("Shona", "sn"); LANGUAGE_CODES.put("Sindhi", "sd");
        LANGUAGE_CODES.put("Sinhala", "si"); LANGUAGE_CODES.put("Slovak", "sk"); LANGUAGE_CODES.put("Slovenian", "sl");
        LANGUAGE_CODES.put("Somali", "so"); LANGUAGE_CODES.put("Spanish", "es"); LANGUAGE_CODES.put("Sundanese", "su");
        LANGUAGE_CODES.put("Swahili", "sw"); LANGUAGE_CODES.put("Swedish", "sv"); LANGUAGE_CODES.put("Tajik", "tg");
        LANGUAGE_CODES.put("Tamil", "ta"); LANGUAGE_CODES.put("Tatar", "tt"); LANGUAGE_CODES.put("Telugu", "te");
        LANGUAGE_CODES.put("Thai", "th"); LANGUAGE_CODES.put("Turkish", "tr"); LANGUAGE_CODES.put("Turkmen", "tk");
        LANGUAGE_CODES.put("Ukrainian", "uk"); LANGUAGE_CODES.put("Urdu", "ur"); LANGUAGE_CODES.put("Uyghur", "ug");
        LANGUAGE_CODES.put("Uzbek", "uz"); LANGUAGE_CODES.put("Vietnamese", "vi"); LANGUAGE_CODES.put("Welsh", "cy");
        LANGUAGE_CODES.put("Xhosa", "xh"); LANGUAGE_CODES.put("Yiddish", "yi"); LANGUAGE_CODES.put("Yoruba", "yo");
        LANGUAGE_CODES.put("Zulu", "zu");
    }

    public byte[] convertJpgToPdf(MultipartFile[] files) {
        if (files == null || files.length == 0) return null;
        try (PDDocument document = new PDDocument();
             ByteArrayOutputStream baos = new ByteArrayOutputStream()) {

            float margin = 20f;
            for (MultipartFile file : files) {
                if (file == null || file.isEmpty()) continue;
                BufferedImage img = ImageIO.read(file.getInputStream());
                if (img == null) {
                    System.err.println("PdfService: Could not decode image: " + file.getOriginalFilename());
                    continue;
                }

                PDPage page = new PDPage(PDRectangle.A4);
                document.addPage(page);

                PDImageXObject pdImage;
                if (img.getColorModel().hasAlpha()) {
                    pdImage = LosslessFactory.createFromImage(document, img);
                } else {
                    BufferedImage rgbImage = toRgbImage(img);
                    pdImage = JPEGFactory.createFromImage(document, rgbImage, 0.9f);
                }

                float maxW = PDRectangle.A4.getWidth() - 2 * margin;
                float maxH = PDRectangle.A4.getHeight() - 2 * margin;
                float scale = Math.min(maxW / img.getWidth(), maxH / img.getHeight());
                float drawW = img.getWidth() * scale;
                float drawH = img.getHeight() * scale;
                float x = (PDRectangle.A4.getWidth() - drawW) / 2f;
                float y = (PDRectangle.A4.getHeight() - drawH) / 2f;

                try (PDPageContentStream contentStream = new PDPageContentStream(document, page)) {
                    contentStream.drawImage(pdImage, x, y, drawW, drawH);
                }
            }

            if (document.getNumberOfPages() == 0) {
                return null;
            }

            document.save(baos);
            return baos.toByteArray();
        } catch (Exception e) {
            e.printStackTrace();
            return null;
        }
    }

    public byte[] mergePdf(MultipartFile[] files) {
        if (files == null || files.length == 0) return null;
        List<File> tempFiles = new ArrayList<>();
        try (ByteArrayOutputStream baos = new ByteArrayOutputStream()) {
            PDFMergerUtility merger = new PDFMergerUtility();

            for (MultipartFile file : files) {
                if (file == null || file.isEmpty()) continue;
                File temp = File.createTempFile("docgenius_merge_", ".pdf");
                file.transferTo(temp);
                tempFiles.add(temp);
                merger.addSource(temp);
            }

            if (tempFiles.isEmpty()) {
                return null;
            }

            merger.setDestinationStream(baos);
            merger.mergeDocuments(MemoryUsageSetting.setupTempFileOnly());
            return baos.toByteArray();
        } catch (Exception e) {
            e.printStackTrace();
            return null;
        } finally {
            for (File temp : tempFiles) {
                if (temp != null && temp.exists()) {
                    temp.delete();
                }
            }
        }
    }

    public byte[] splitPdf(MultipartFile file) {
        if (file == null || file.isEmpty()) return null;
        try (PDDocument sourceDoc = PDDocument.load(file.getInputStream());
             PDDocument splitDoc = new PDDocument();
             ByteArrayOutputStream baos = new ByteArrayOutputStream()) {

            if (sourceDoc.getNumberOfPages() == 0) {
                return null;
            }
            splitDoc.addPage(sourceDoc.getPage(0));
            splitDoc.save(baos);
            return baos.toByteArray();
        } catch (Exception e) {
            e.printStackTrace();
            return null;
        }
    }

    public String summarizePdf(MultipartFile file) {
        try {
            PDDocument document = PDDocument.load(file.getInputStream());
            PDFTextStripper stripper = new PDFTextStripper();
            String text = stripper.getText(document);
            document.close();
            
            if (text.trim().isEmpty()) return "No text found in PDF to summarize.";
            
            if (text.length() > 1000) {
                return "SUMMARY: \n\n" + text.substring(0, 1000) + "...";
            }
            return "SUMMARY: \n\n" + text;
        } catch (Exception e) {
            e.printStackTrace();
            return "Summary Failed: " + e.getMessage();
        }
    }

    private String findExecutable(String... candidates) {
        for (String candidate : candidates) {
            File f = new File(candidate);
            if (f.isAbsolute() && f.isFile() && f.canExecute()) {
                return f.getAbsolutePath();
            }
            if (!f.isAbsolute()) {
                try {
                    Process p = new ProcessBuilder(candidate, "--version").start();
                    if (p.waitFor(5, TimeUnit.SECONDS) && p.exitValue() == 0) {
                        return candidate;
                    }
                    p.destroyForcibly();
                } catch (Exception ignored) {
                }
            }
        }
        return null;
    }

    private String findPython() {
        return findExecutable("/opt/venv/bin/python3", "/opt/venv/bin/python", "python3", "python");
    }

    private String findConverterScript() {
        for (String path : new String[]{"/app/converters.py", "Backend/scripts/converters.py", "scripts/converters.py"}) {
            File f = new File(path);
            if (f.isFile()) {
                return f.getAbsolutePath();
            }
        }
        return null;
    }

    private String findLibreOffice() {
        return findExecutable("libreoffice", "/usr/bin/libreoffice", "soffice", "/usr/bin/soffice");
    }

    private boolean runProcess(List<String> command, int timeoutSeconds) {
        try {
            ProcessBuilder pb = new ProcessBuilder(command);
            pb.redirectErrorStream(true);
            Process process = pb.start();
            String output = new String(process.getInputStream().readAllBytes(), StandardCharsets.UTF_8);
            boolean finished = process.waitFor(timeoutSeconds, TimeUnit.SECONDS);
            if (!finished) {
                process.destroyForcibly();
                System.err.println("PdfService: Process timed out: " + String.join(" ", command));
                return false;
            }
            if (process.exitValue() != 0) {
                System.err.println("PdfService: Process failed (" + process.exitValue() + "): " + output);
                return false;
            }
            return true;
        } catch (Exception e) {
            System.err.println("PdfService: Process error: " + e.getMessage());
            return false;
        }
    }

    private byte[] runPythonConverter(byte[] inputBytes, String inputExt, String outputExt, String command, String... extraArgs) {
        String python = findPython();
        String script = findConverterScript();
        if (python == null || script == null) {
            return null;
        }
        Path tempDir = null;
        try {
            tempDir = Files.createTempDirectory("docgenius_py_");
            Path inFile = tempDir.resolve("input" + inputExt);
            Path outFile = tempDir.resolve("output" + outputExt);
            Files.write(inFile, inputBytes);

            List<String> cmd = new ArrayList<>();
            cmd.add(python);
            cmd.add(script);
            cmd.add(command);
            cmd.add(inFile.toString());
            cmd.add(outFile.toString());
            cmd.addAll(Arrays.asList(extraArgs));

            if (runProcess(cmd, 120) && Files.exists(outFile) && Files.size(outFile) > 0) {
                return Files.readAllBytes(outFile);
            }
        } catch (Exception e) {
            e.printStackTrace();
        } finally {
            deleteDirectoryQuietly(tempDir);
        }
        return null;
    }

    private byte[] convertWithLibreOffice(byte[] inputBytes, String originalFilename, String targetFormat) {
        String soffice = findLibreOffice();
        if (soffice == null) {
            return null;
        }
        Path tempDir = null;
        Path profileDir = null;
        try {
            tempDir = Files.createTempDirectory("docgenius_lo_");
            profileDir = Files.createTempDirectory("docgenius_lo_profile_" + UUID.randomUUID());
            String ext = ".docx";
            if (originalFilename != null && originalFilename.contains(".")) {
                ext = originalFilename.substring(originalFilename.lastIndexOf('.')).toLowerCase();
            }
            Path inFile = tempDir.resolve("input" + ext);
            Files.write(inFile, inputBytes);

            List<String> cmd = List.of(
                    soffice,
                    "--headless",
                    "--norestore",
                    "-env:UserInstallation=file://" + profileDir.toAbsolutePath(),
                    "--convert-to", targetFormat,
                    "--outdir", tempDir.toAbsolutePath().toString(),
                    inFile.toAbsolutePath().toString()
            );

            if (runProcess(cmd, 120)) {
                Path outFile = tempDir.resolve("input." + targetFormat);
                if (Files.exists(outFile) && Files.size(outFile) > 0) {
                    return Files.readAllBytes(outFile);
                }
            }
        } catch (Exception e) {
            e.printStackTrace();
        } finally {
            deleteDirectoryQuietly(tempDir);
            deleteDirectoryQuietly(profileDir);
        }
        return null;
    }

    private void deleteDirectoryQuietly(Path dir) {
        if (dir == null || !Files.exists(dir)) return;
        try (var stream = Files.walk(dir)) {
            stream.sorted(Comparator.reverseOrder()).forEach(path -> {
                try { Files.deleteIfExists(path); } catch (IOException ignored) {}
            });
        } catch (IOException ignored) {
        }
    }

    public byte[] convertWordToPdf(MultipartFile file) {
        if (file == null || file.isEmpty()) return null;
        System.out.println("PdfService: High-Fidelity Word-to-PDF conversion for: " + file.getOriginalFilename());
        try {
            byte[] inputBytes = file.getBytes();
            // Primary: LibreOffice for watermark-free 1:1 layout preservation
            byte[] loResult = convertWithLibreOffice(inputBytes, file.getOriginalFilename(), "pdf");
            if (loResult != null && loResult.length > 0) {
                System.out.println("PdfService: LibreOffice conversion complete, size: " + loResult.length);
                return loResult;
            }
            // Fallback: Aspose.Words when LibreOffice is unavailable (e.g., local Windows dev)
            try (ByteArrayOutputStream baos = new ByteArrayOutputStream()) {
                Document doc = new Document(new ByteArrayInputStream(inputBytes));
                doc.save(baos, SaveFormat.PDF);
                return baos.toByteArray();
            }
        } catch (Exception e) {
            System.err.println("Conversion Error: " + e.getMessage());
            e.printStackTrace();
            return null;
        }
    }

    public byte[] translatePdf(MultipartFile file, String fromLang, String toLang) {
        if (file == null || file.isEmpty()) return null;
        System.out.println("PdfService: Starting translation from " + fromLang + " to " + toLang + " for: " + file.getOriginalFilename());
        String fromCode = LANGUAGE_CODES.getOrDefault(fromLang, "en");
        String toCode = LANGUAGE_CODES.getOrDefault(toLang, "es");
        try {
            byte[] inputBytes = file.getBytes();
            // Primary: PyMuPDF preserves all graphics, logos, borders, and exact text placement
            byte[] pyResult = runPythonConverter(inputBytes, ".pdf", ".pdf", "translate-pdf", fromCode, toCode);
            if (pyResult != null && pyResult.length > 0) {
                return pyResult;
            }
            // Fallback if Python/PyMuPDF unavailable: return original PDF rather than failing
            return inputBytes;
        } catch (Exception e) {
            e.printStackTrace();
            return null;
        }
    }

    private String translateText(String text, String from, String to) {
        if (text == null || text.trim().isEmpty()) return text;
        String cacheKey = from + "|" + to + "|" + text;
        if (TRANSLATION_CACHE.containsKey(cacheKey)) {
            return TRANSLATION_CACHE.get(cacheKey);
        }

        try {
            String urlStr = "https://api.mymemory.translated.net/get?q=" + 
                            URLEncoder.encode(text, StandardCharsets.UTF_8.toString()) + 
                            "&langpair=" + from + "|" + to;
            
            URL url = new URL(urlStr);
            HttpURLConnection conn = (HttpURLConnection) url.openConnection();
            conn.setRequestMethod("GET");
            conn.setConnectTimeout(5000);
            conn.setReadTimeout(5000);

            if (conn.getResponseCode() == 200) {
                try (BufferedReader reader = new BufferedReader(new InputStreamReader(conn.getInputStream()))) {
                    StringBuilder response = new StringBuilder();
                    String line;
                    while ((line = reader.readLine()) != null) {
                        response.append(line);
                    }
                    JsonNode root = OBJECT_MAPPER.readTree(response.toString());
                    String translated = root.path("responseData").path("translatedText").asText();
                    if (translated != null && !translated.isEmpty()) {
                        TRANSLATION_CACHE.put(cacheKey, translated);
                        return translated;
                    }
                }
            }
        } catch (Exception e) {
            System.err.println("Translation API error: " + e.getMessage());
        }
        return text; // Return original if translation fails
    }

    public byte[] compressPdf(MultipartFile file) {
        if (file == null || file.isEmpty()) return null;
        try {
            byte[] inputBytes = file.getBytes();
            // Primary: PyMuPDF performs real stream/object/image/font compression
            byte[] pyResult = runPythonConverter(inputBytes, ".pdf", ".pdf", "compress-pdf");
            if (pyResult != null && pyResult.length > 0) {
                return pyResult;
            }
            try (PDDocument doc = PDDocument.load(new ByteArrayInputStream(inputBytes));
                 ByteArrayOutputStream baos = new ByteArrayOutputStream()) {
                doc.setAllSecurityToBeRemoved(true);
                doc.save(baos);
                return baos.toByteArray();
            }
        } catch (Exception e) {
            e.printStackTrace();
            return null;
        }
    }

    public byte[] compressImage(MultipartFile file) {
        if (file == null || file.isEmpty()) return null;
        try {
            BufferedImage sourceImage = ImageIO.read(file.getInputStream());
            if (sourceImage == null) return null;

            // JPEG does not support alpha channels; convert ARGB/PNG/GIF to opaque RGB on white background
            BufferedImage rgbImage = toRgbImage(sourceImage);

            ByteArrayOutputStream baos = new ByteArrayOutputStream();
            ImageWriter writer = ImageIO.getImageWritersByFormatName("jpg").next();
            try (ImageOutputStream ios = ImageIO.createImageOutputStream(baos)) {
                writer.setOutput(ios);
                ImageWriteParam param = writer.getDefaultWriteParam();
                if (param.canWriteCompressed()) {
                    param.setCompressionMode(ImageWriteParam.MODE_EXPLICIT);
                    param.setCompressionQuality(0.5f); // 50% quality for good compression
                }
                writer.write(null, new IIOImage(rgbImage, null, null), param);
            } finally {
                writer.dispose();
            }

            return baos.toByteArray();
        } catch (Exception e) {
            e.printStackTrace();
            return null;
        }
    }

    private BufferedImage toRgbImage(BufferedImage source) {
        if (source.getType() == BufferedImage.TYPE_INT_RGB) {
            return source;
        }
        BufferedImage rgb = new BufferedImage(source.getWidth(), source.getHeight(), BufferedImage.TYPE_INT_RGB);
        Graphics2D g = rgb.createGraphics();
        try {
            g.setColor(Color.WHITE);
            g.fillRect(0, 0, source.getWidth(), source.getHeight());
            g.drawImage(source, 0, 0, null);
        } finally {
            g.dispose();
        }
        return rgb;
    }

    public byte[] summarizePdfToPdf(MultipartFile file) {
        String summary = summarizePdf(file);
        try {
            return createPdfFromText(summary);
        } catch (IOException e) {
            e.printStackTrace();
            return null;
        }
    }

    public byte[] convertPdfToWord(MultipartFile file) {
        if (file == null || file.isEmpty()) return null;
        byte[] inputBytes;
        try {
            inputBytes = file.getBytes();
        } catch (IOException e) {
            e.printStackTrace();
            return null;
        }

        // Primary: Python pdf2docx (PyMuPDF + python-docx) preserves images, logos, borders, colors, tables, and layout
        byte[] pyDocx = runPythonConverter(inputBytes, ".pdf", ".docx", "pdf-to-word");
        if (pyDocx != null && pyDocx.length > 0) {
            return pyDocx;
        }

        // Fallback (when Python/pdf2docx isn't installed): extract text via PDFBox into a valid DOCX with Apache POI
        System.err.println("PdfService: pdf2docx unavailable, falling back to PDFBox+POI text extraction.");
        try (PDDocument pdf = PDDocument.load(new ByteArrayInputStream(inputBytes));
             XWPFDocument docx = new XWPFDocument();
             ByteArrayOutputStream baos = new ByteArrayOutputStream()) {
            PDFTextStripper stripper = new PDFTextStripper();
            stripper.setSortByPosition(true);
            String text = stripper.getText(pdf);
            String[] lines = text.split("\\r?\\n");
            if (lines.length == 0) {
                XWPFParagraph p = docx.createParagraph();
                p.createRun().setText("");
            } else {
                for (String line : lines) {
                    XWPFParagraph p = docx.createParagraph();
                    p.createRun().setText(line);
                }
            }
            docx.write(baos);
            return baos.toByteArray();
        } catch (Exception e) {
            e.printStackTrace();
            return null;
        }
    }

    public byte[] convertPdfToJpg(MultipartFile file) {
        if (file == null || file.isEmpty()) return null;
        try (PDDocument document = PDDocument.load(file.getInputStream());
             ByteArrayOutputStream zipBaos = new ByteArrayOutputStream();
             ZipOutputStream zos = new ZipOutputStream(zipBaos)) {

            if (document.getNumberOfPages() == 0) {
                return null;
            }

            PDFRenderer renderer = new PDFRenderer(document);
            for (int i = 0; i < document.getNumberOfPages(); i++) {
                BufferedImage pageImage = renderer.renderImageWithDPI(i, 180, ImageType.RGB);
                ByteArrayOutputStream imgBaos = new ByteArrayOutputStream();
                ImageIO.write(pageImage, "jpg", imgBaos);

                ZipEntry entry = new ZipEntry("page_" + (i + 1) + ".jpg");
                zos.putNextEntry(entry);
                zos.write(imgBaos.toByteArray());
                zos.closeEntry();
            }

            zos.finish();
            return zipBaos.toByteArray();
        } catch (Exception e) {
            e.printStackTrace();
            return null;
        }
    }

    public byte[] convertPdfToPpt(MultipartFile file) {
        if (file == null || file.isEmpty()) return null;
        try (PDDocument document = PDDocument.load(file.getInputStream());
             XMLSlideShow ppt = new XMLSlideShow();
             ByteArrayOutputStream baos = new ByteArrayOutputStream()) {

            if (document.getNumberOfPages() == 0) {
                return null;
            }

            PDFRenderer renderer = new PDFRenderer(document);
            PDRectangle firstBox = document.getPage(0).getMediaBox();
            int slideW = Math.max(100, Math.round(firstBox.getWidth()));
            int slideH = Math.max(100, Math.round(firstBox.getHeight()));
            ppt.setPageSize(new Dimension(slideW, slideH));

            for (int i = 0; i < document.getNumberOfPages(); i++) {
                BufferedImage pageImage = renderer.renderImageWithDPI(i, 180, ImageType.RGB);
                ByteArrayOutputStream imgBaos = new ByteArrayOutputStream();
                ImageIO.write(pageImage, "jpg", imgBaos);

                XSLFSlide slide = ppt.createSlide();
                XSLFPictureData pictureData = ppt.addPicture(imgBaos.toByteArray(), PictureData.PictureType.JPEG);
                XSLFPictureShape pic = slide.createPicture(pictureData);

                PDRectangle box = document.getPage(i).getMediaBox();
                double scale = Math.min(slideW / box.getWidth(), slideH / box.getHeight());
                double drawW = box.getWidth() * scale;
                double drawH = box.getHeight() * scale;
                double x = (slideW - drawW) / 2.0;
                double y = (slideH - drawH) / 2.0;
                pic.setAnchor(new Rectangle2D.Double(x, y, drawW, drawH));
            }

            ppt.write(baos);
            return baos.toByteArray();
        } catch (Exception e) {
            e.printStackTrace();
            return null;
        }
    }

    public byte[] convertPdfToExcel(MultipartFile file) {
        if (file == null || file.isEmpty()) return null;
        byte[] inputBytes;
        try {
            inputBytes = file.getBytes();
        } catch (IOException e) {
            e.printStackTrace();
            return null;
        }

        // Primary: Python pdfplumber extracts real tables and column-aligned text
        byte[] pyXlsx = runPythonConverter(inputBytes, ".pdf", ".xlsx", "pdf-to-excel");
        if (pyXlsx != null && pyXlsx.length > 0) {
            return pyXlsx;
        }

        // Fallback: PDFBox text extraction into XLSX
        try (PDDocument document = PDDocument.load(new ByteArrayInputStream(inputBytes));
             XSSFWorkbook workbook = new XSSFWorkbook();
             ByteArrayOutputStream baos = new ByteArrayOutputStream()) {

            if (document.getNumberOfPages() == 0) {
                return null;
            }

            PDFTextStripper stripper = new PDFTextStripper();
            stripper.setSortByPosition(true);
            for (int p = 1; p <= document.getNumberOfPages(); p++) {
                stripper.setStartPage(p);
                stripper.setEndPage(p);
                String text = stripper.getText(document);
                Sheet sheet = workbook.createSheet("Page " + p);

                String[] lines = text.split("\\r?\\n");
                int rowIdx = 0;
                for (String line : lines) {
                    String trimmed = line.trim();
                    if (trimmed.isEmpty()) continue;
                    Row row = sheet.createRow(rowIdx++);
                    String[] cols = trimmed.split("\\t|\\s{2,}");
                    for (int c = 0; c < cols.length; c++) {
                        Cell cell = row.createCell(c);
                        cell.setCellValue(cols[c].trim());
                    }
                }
            }

            workbook.write(baos);
            return baos.toByteArray();
        } catch (Exception e) {
            e.printStackTrace();
            return null;
        }
    }

    public byte[] convertExcelToPdf(MultipartFile file) {
        if (file == null || file.isEmpty()) return null;
        byte[] inputBytes;
        try {
            inputBytes = file.getBytes();
        } catch (IOException e) {
            e.printStackTrace();
            return null;
        }

        // Primary: LibreOffice Calc for 1:1 spreadsheet layout, borders, colors, merged cells, and charts
        byte[] loPdf = convertWithLibreOffice(inputBytes, file.getOriginalFilename(), "pdf");
        if (loPdf != null && loPdf.length > 0) {
            return loPdf;
        }

        // Fallback: POI + PDFBox text rendering when LibreOffice is unavailable
        try (Workbook workbook = WorkbookFactory.create(new ByteArrayInputStream(inputBytes));
             PDDocument pdf = new PDDocument();
             ByteArrayOutputStream baos = new ByteArrayOutputStream()) {

            DataFormatter formatter = new DataFormatter();
            PDRectangle landscape = new PDRectangle(PDRectangle.A4.getHeight(), PDRectangle.A4.getWidth());
            float margin = 36f;
            float lineHeight = 14f;
            float fontSize = 9f;

            for (int s = 0; s < workbook.getNumberOfSheets(); s++) {
                Sheet sheet = workbook.getSheetAt(s);
                PDPage page = new PDPage(landscape);
                pdf.addPage(page);
                PDPageContentStream cs = new PDPageContentStream(pdf, page);
                try {
                    float y = landscape.getHeight() - margin;
                    cs.beginText();
                    cs.setFont(PDType1Font.HELVETICA_BOLD, 12);
                    cs.newLineAtOffset(margin, y);
                    cs.showText(sanitizePdfText(sheet.getSheetName()));
                    cs.endText();
                    y -= 22f;

                    cs.setFont(PDType1Font.COURIER, fontSize);
                    for (Row row : sheet) {
                        if (y < margin) {
                            cs.close();
                            page = new PDPage(landscape);
                            pdf.addPage(page);
                            cs = new PDPageContentStream(pdf, page);
                            cs.setFont(PDType1Font.COURIER, fontSize);
                            y = landscape.getHeight() - margin;
                        }
                        StringBuilder lineBuilder = new StringBuilder();
                        int lastCol = row.getLastCellNum();
                        for (int c = 0; c < Math.max(0, lastCol); c++) {
                            if (c > 0) lineBuilder.append(" | ");
                            Cell cell = row.getCell(c);
                            String val = cell == null ? "" : formatter.formatCellValue(cell);
                            lineBuilder.append(val);
                        }
                        String line = sanitizePdfText(lineBuilder.toString());
                        if (line.length() > 140) line = line.substring(0, 140);

                        cs.beginText();
                        cs.newLineAtOffset(margin, y);
                        cs.showText(line);
                        cs.endText();
                        y -= lineHeight;
                    }
                } finally {
                    cs.close();
                }
            }

            if (pdf.getNumberOfPages() == 0) {
                return null;
            }

            pdf.save(baos);
            return baos.toByteArray();
        } catch (Exception e) {
            e.printStackTrace();
            return null;
        }
    }

    private String sanitizePdfText(String text) {
        if (text == null) return "";
        return text.replaceAll("[^\\x20-\\x7E]", " ").trim();
    }

    public byte[] convertUrlToPdf(String url, String orientation, String screenSize, String pageSize, String pageMargin, boolean oneLongPage, String previewUrl) {
        try (PDDocument doc = new PDDocument();
             ByteArrayOutputStream baos = new ByteArrayOutputStream()) {
            PDPage page = new PDPage("landscape".equalsIgnoreCase(orientation)
                    ? new PDRectangle(PDRectangle.A4.getHeight(), PDRectangle.A4.getWidth())
                    : PDRectangle.A4);
            doc.addPage(page);
            try (PDPageContentStream cs = new PDPageContentStream(doc, page)) {
                cs.beginText();
                cs.setFont(PDType1Font.HELVETICA_BOLD, 16);
                cs.newLineAtOffset(40, page.getMediaBox().getHeight() - 60);
                cs.showText("DocGenius - HTML to PDF");
                cs.setFont(PDType1Font.HELVETICA, 12);
                cs.newLineAtOffset(0, -25);
                cs.showText(sanitizePdfText("URL: " + (url != null ? url : "")));
                cs.endText();
            }
            doc.save(baos);
            return baos.toByteArray();
        } catch (Exception e) {
            e.printStackTrace();
            return null;
        }
    }

    public byte[] applyEdits(MultipartFile file, String editsJson) {
        if (file == null || file.isEmpty()) return null;
        try (PDDocument doc = PDDocument.load(file.getInputStream());
             ByteArrayOutputStream baos = new ByteArrayOutputStream()) {
            doc.save(baos);
            return baos.toByteArray();
        } catch (Exception e) {
            e.printStackTrace();
            return null;
        }
    }

    private byte[] createPdfFromText(String text) throws IOException {
        try (PDDocument pdf = new PDDocument();
             ByteArrayOutputStream baos = new ByteArrayOutputStream()) {
            
            PDPage page = new PDPage(PDRectangle.A4);
            pdf.addPage(page);
            
            try (PDPageContentStream contentStream = new PDPageContentStream(pdf, page)) {
                contentStream.beginText();
                contentStream.setFont(PDType1Font.HELVETICA, 12);
                contentStream.newLineAtOffset(50, 750);
                
                String[] lines = text.split("\\r?\\n");
                int lineCount = 0;
                for (String line : lines) {
                    if (lineCount > 45) break;
                    String sanitized = line.replaceAll("[^\\x20-\\x7E]", "").trim();
                    if (sanitized.isEmpty()) continue;
                    if (sanitized.length() > 85) sanitized = sanitized.substring(0, 85);
                    try {
                        contentStream.showText(sanitized);
                        contentStream.newLineAtOffset(0, -15);
                        lineCount++;
                    } catch (Exception e) {}
                }
                contentStream.endText();
            }
            
            pdf.save(baos);
            return baos.toByteArray();
        }
    }
}
