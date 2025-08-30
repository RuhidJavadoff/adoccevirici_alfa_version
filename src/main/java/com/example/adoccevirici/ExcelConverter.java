package com.example.adoccevirici;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import technology.tabula.ObjectExtractor;
import technology.tabula.Page;
import technology.tabula.RectangularTextContainer;
import technology.tabula.Table;
import technology.tabula.extractors.SpreadsheetExtractionAlgorithm;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

public class ExcelConverter {

    private static final String[] HEADERS = {
            "№", "Əməliyyat tarixi", "GB nömrəsi", "Malın adı", "Miqdarı", "Ölçü vahidi",
            "İnvoys dəyəri", "Valyuta", "Valyuta məzənnəsi", "Gömrük dəyəri", "Statistik dəyəri",
            "Daşıma xərci", "1. Gömrük yığımları", "2. Gömrük rüsumları", "3. Gömrük orqanları tərəfindən alınan vergilər",
            "4. Digər gömrük ödənişləri"
    };

    public void createExcelReport(File mainDateFolder, File outputFile) throws IOException {
        XSSFWorkbook workbook = new XSSFWorkbook();
        XSSFSheet sheet = workbook.createSheet("Hesabat");

        CellStyle headerStyle = createHeaderStyle(workbook);
        Row headerRow = sheet.createRow(0);
        for (int i = 0; i < HEADERS.length; i++) {
            Cell cell = headerRow.createCell(i);
            cell.setCellValue(HEADERS[i]);
            cell.setCellStyle(headerStyle);
        }

        int rowNum = 1;
        File[] unzippedAdocFolders = mainDateFolder.listFiles(File::isDirectory);

        if (unzippedAdocFolders != null) {
            for (File singleAdocFolder : unzippedAdocFolders) {
                System.out.println("------------------------------------------");
                System.out.println("LOG: '" + singleAdocFolder.getName() + "' qovluğu emal edilir.");

                Map<String, String> commonData = new HashMap<>();
                List<Map<String, String>> goodsData = new ArrayList<>();

                File[] pdfsInFolder = singleAdocFolder.listFiles((dir, name) -> name.toLowerCase().endsWith(".pdf"));
                if (pdfsInFolder != null) {
                    for (File pdf : pdfsInFolder) {
                        try {
                            extractCommonDataFromText(pdf, commonData);
                            extractGoodsData(pdf, goodsData, commonData);
                        } catch (Exception e) {
                            System.err.println("XƏTA: " + pdf.getName() + " faylını oxuyarkən problem yarandı: " + e.getMessage());
                        }
                    }
                }

                if (goodsData.isEmpty()) {
                    System.out.println("LOG: Detallı mal siyahısı tapılmadı, yalnız ümumi məlumatlar yazılır.");
                    Row row = sheet.createRow(rowNum++);
                    populateRow(row, commonData, new HashMap<>(), rowNum);
                } else {
                    System.out.println("LOG: " + goodsData.size() + " ədəd mal tapıldı və Excel-ə yazılır.");
                    for (Map<String, String> good : goodsData) {
                        Row row = sheet.createRow(rowNum++);
                        populateRow(row, commonData, good, rowNum);
                    }
                }
            }
        }

        for(int i = 0; i < HEADERS.length; i++) {
            sheet.autoSizeColumn(i);
        }

        try (FileOutputStream outputStream = new FileOutputStream(outputFile)) {
            workbook.write(outputStream);
        }
        workbook.close();
    }

    private void populateRow(Row row, Map<String, String> commonData, Map<String, String> goodData, int index) {
        row.createCell(0).setCellValue(index);
        row.createCell(1).setCellValue(commonData.getOrDefault("Tarix", ""));
        row.createCell(2).setCellValue(goodData.getOrDefault("GBN", commonData.getOrDefault("GBN", "")));
        row.createCell(3).setCellValue(goodData.getOrDefault("MalAdi", commonData.getOrDefault("UmumiMalAdi", "")));
        row.createCell(4).setCellValue(goodData.getOrDefault("Miqdar", ""));
        row.createCell(5).setCellValue(goodData.getOrDefault("OlcuVahidi", ""));
        row.createCell(6).setCellValue(commonData.getOrDefault("StatistikDeyeri", ""));
        row.createCell(7).setCellValue(commonData.getOrDefault("Valyuta", ""));
        row.createCell(8).setCellValue(commonData.getOrDefault("Mezenne", ""));
        row.createCell(9).setCellValue(goodData.getOrDefault("GomrukDeyeri", ""));
        row.createCell(10).setCellValue(commonData.getOrDefault("StatistikDeyeri", ""));
    }

    private void extractGoodsData(File pdfFile, List<Map<String, String>> goodsList, Map<String, String> commonData) throws IOException {
        // Plan A: Cədvəl axtarmaq
        try (PDDocument document = PDDocument.load(pdfFile)) {
            SpreadsheetExtractionAlgorithm sea = new SpreadsheetExtractionAlgorithm();
            Page page = new ObjectExtractor(document).extract(1);
            List<Table> tables = sea.extract(page);

            if (!tables.isEmpty() && tables.get(0).getRowCount() > 1) {
                System.out.println("LOG: " + pdfFile.getName() + " faylında cədvəl tapıldı. Tabula ilə oxunur.");
                List<List<RectangularTextContainer>> rows = tables.get(0).getRows();
                for (int i = 1; i < rows.size(); i++) {
                    List<RectangularTextContainer> tableRow = rows.get(i);
                    if (tableRow.size() < 5) continue;
                    Map<String, String> good = new HashMap<>();
                    good.put("GBN", tableRow.get(0).getText().trim());
                    good.put("MalAdi", tableRow.get(1).getText().trim());
                    good.put("Miqdar", tableRow.get(3).getText().split("\r")[0].trim());
                    good.put("OlcuVahidi", "kq");
                    good.put("GomrukDeyeri", tableRow.get(4).getText().trim());
                    goodsList.add(good);
                }
                return;
            }
        }

        // Plan B: Əgər cədvəl tapılmasa, mətndən axtarmaq
        System.out.println("LOG: " + pdfFile.getName() + " faylında cədvəl tapılmadı. Mətn axtarılır.");
        String text;
        try (PDDocument document = PDDocument.load(pdfFile)){
            text = new PDFTextStripper().getText(document);
        }

        String gbN = findValue(text, "Bəyannamə nömrəsi\\s*\"?,?(\\d{16})\"?");
        if (!gbN.isEmpty()) {
            updateMapIfFound(commonData, "GBN", gbN);
            System.out.println("LOG: Mətndən GB Nömrəsi tapıldı: " + gbN);
        }

        // Mürəkkəb mal siyahısını ("A-30 ədəd, B-40 ədəd") tapmaq üçün
        Matcher listMatcher = Pattern.compile("1-\\s*mala\\s*aiddir\\.\\s*Əvvəli\\s*31\\s*qr\\.([\\s\\S]*?)(?=Qrafa 40|YEKUN)").matcher(text);
        if (listMatcher.find()) {
            String goodsBlock = listMatcher.group(1);
            // Hər bir malı vergüllə ayırırıq
            String[] items = goodsBlock.split(",");
            for (String item : items) {
                // Hər bir malın adını və sayını tapırıq
                Matcher itemMatcher = Pattern.compile("([\\w\\s./-]+?)\\s*-?\\s*(\\d+)\\s*ədəd").matcher(item);
                if (itemMatcher.find()) {
                    Map<String, String> good = new HashMap<>();
                    good.put("MalAdi", itemMatcher.group(1).replace("\n", " ").trim());
                    good.put("Miqdar", itemMatcher.group(2).trim());
                    good.put("OlcuVahidi", "ədəd");
                    goodsList.add(good);
                    System.out.println("LOG: Mətndən mal tapıldı: " + good.get("MalAdi"));
                }
            }
        }
    }

    private void extractCommonDataFromText(File pdfFile, Map<String, String> dataMap) throws IOException {
        String text;
        try (PDDocument document = PDDocument.load(pdfFile)) {
            text = new PDFTextStripper().getText(document);
        }

        updateMapIfFound(dataMap, "Tarix", findValue(text, "Qeydiyyat tar[itx]+\\s*(\\d{2}\\.\\d{2}\\.\\d{4})"));
        updateMapIfFound(dataMap, "Mezenne", findValue(text, "1[\\$€]\\s*-\\s*([\\d,.]+)"));
        updateMapIfFound(dataMap, "StatistikDeyeri", findValue(text, "46\\.\\s*Statistik\\s*d[ə.]y[ə.]r\\s*([\\d,.]+)"));

        // Ümumi mal adını tapmaq üçün daha etibarlı Regex
        Matcher malAdiMatcher = Pattern.compile("istehsalı,\\s*([\\s\\S]*?)(?=Seriya N:|İstehsal ili:|Qrafa 40)", Pattern.DOTALL).matcher(text);
        if (malAdiMatcher.find()) {
            updateMapIfFound(dataMap, "UmumiMalAdi", malAdiMatcher.group(1).replace("\n", " ").trim());
        }

        if (text.contains("$")) updateMapIfFound(dataMap, "Valyuta", "USD");
        else if (text.contains("€")) updateMapIfFound(dataMap, "Valyuta", "EURO");
    }

    private CellStyle createHeaderStyle(XSSFWorkbook workbook) {
        CellStyle style = workbook.createCellStyle();
        Font font = workbook.createFont();
        font.setBold(true);
        font.setColor(IndexedColors.WHITE.getIndex());
        style.setFont(font);
        style.setFillForegroundColor(IndexedColors.DARK_BLUE.getIndex());
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        style.setAlignment(HorizontalAlignment.CENTER);
        return style;
    }

    private String findValue(String text, String regex) {
        Matcher matcher = Pattern.compile(regex, Pattern.CASE_INSENSITIVE).matcher(text);
        if (matcher.find()) {
            return matcher.group(1).trim();
        }
        return "";
    }

    private void updateMapIfFound(Map<String, String> map, String key, String value) {
        if (value != null && !value.isEmpty()) {
            map.putIfAbsent(key, value);
        }
    }
}
