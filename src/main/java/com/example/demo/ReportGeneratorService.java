package com.example.demo;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.AreaReference;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xddf.usermodel.XDDFColor;
import org.apache.poi.xddf.usermodel.XDDFLineProperties;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.apache.poi.xddf.usermodel.XDDFSolidFillProperties;
import org.apache.poi.xddf.usermodel.chart.AxisCrossBetween;
import org.apache.poi.xddf.usermodel.chart.AxisOrientation;
import org.apache.poi.xddf.usermodel.chart.AxisPosition;
import org.apache.poi.xddf.usermodel.chart.BarDirection;
import org.apache.poi.xddf.usermodel.chart.ChartTypes;
import org.apache.poi.xddf.usermodel.chart.MarkerStyle;
import org.apache.poi.xddf.usermodel.chart.XDDFBarChartData;
import org.apache.poi.xddf.usermodel.chart.XDDFCategoryAxis;
import org.apache.poi.xddf.usermodel.chart.XDDFDataSource;
import org.apache.poi.xddf.usermodel.chart.XDDFDataSourcesFactory;
import org.apache.poi.xddf.usermodel.chart.XDDFLineChartData;
import org.apache.poi.xddf.usermodel.chart.XDDFNumericalDataSource;
import org.apache.poi.xddf.usermodel.chart.XDDFValueAxis;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFChart;
import org.apache.poi.xssf.usermodel.XSSFClientAnchor;
import org.apache.poi.xssf.usermodel.XSSFDrawing;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTBarChart;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTBarSer;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDLbls;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTNumFmt;
import org.openxmlformats.schemas.drawingml.x2006.chart.STDLblPos;
import org.springframework.core.io.ClassPathResource;
import org.springframework.stereotype.Service;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.text.DecimalFormat;
import java.text.DecimalFormatSymbols;
import java.time.LocalDate;
import java.time.YearMonth;
import java.time.ZoneId;
import java.util.ArrayList;
import java.util.Comparator;
import java.util.Date;
import java.util.HashMap;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;
import java.util.TreeMap;

/**
 * Đọc template báo cáo (.xlsx) trong classpath, copy data từ file HNX vào,
 * và tạo 2 chart đặt vào đúng vị trí placeholder trong template.
 *
 * Template (src/main/resources/templates/baocao.xlsx) — sheet "Báo cáo":
 *   - B7  : "Phát hành TPCP sơ cấp năm 2026"   (title cell, để nguyên)
 *   - K7  : "Diễn biến lãi suất trúng thầu TPCP 10Y" (title cell, để nguyên)
 *   - B8  : "Bieudo1" (placeholder, sẽ bị xóa & thay bằng bar chart)
 *   - K8  : "Bieudo2" (placeholder, sẽ bị xóa & thay bằng line chart)
 *   - Merged region B8:J15 (chart 1 anchor) và K8:S15 (chart 2 anchor)
 *
 * Data nguồn — file HNX upload:
 *   - Sheet "HNX"          : M2:M7 (kỳ hạn) — N2:N7 (giá trị trúng thầu, tỷ đồng)  → chart 1 (bar)
 *   - Sheet "HNX chi tiết" : H2:H62 (ngày phát hành) — S2:S62 (lãi suất %/năm)      → chart 2 (line)
 *
 * Style chart match ảnh user gửi: màu teal #006666, không title (title ở cell trên),
 * không legend, chart 1 ẩn trục Y + data label phía trên cột, chart 2 trục X format
 * "d/m/yy", trục Y format "0.0".
 */
@Service
public class ReportGeneratorService {

    private static final String TEMPLATE_PATH = "templates/baocao.xlsx";

    /** Sheet name mapping cho file HNX upload (và sheet được copy vào output). */
    private static final String SHEET_HNX_SUMMARY = "HNX";          // trước đây là "HNX1"
    private static final String SHEET_HNX_DETAIL  = "HNX chi tiết"; // trước đây là "HNX2"
    private static final String SHEET_VARIANCE    = "Variance";      // chứa named values cho row GTCG TKC

    /** Màu chủ đạo của chart, theo ảnh báo cáo (dark teal). */
    private static final byte[] CHART_COLOR = {0x00, 0x66, 0x66};

    public byte[] loadTemplate() throws IOException {
        try (InputStream is = new ClassPathResource(TEMPLATE_PATH).getInputStream()) {
            return is.readAllBytes();
        }
    }

    public byte[] fillReport(InputStream hnxInputStream) throws IOException {
        try (XSSFWorkbook hnx = new XSSFWorkbook(hnxInputStream);
             InputStream tplIs = new ClassPathResource(TEMPLATE_PATH).getInputStream();
             XSSFWorkbook wb = new XSSFWorkbook(tplIs);
             ByteArrayOutputStream bos = new ByteArrayOutputStream()) {

            Sheet srcHnx1 = hnx.getSheet(SHEET_HNX_SUMMARY);
            Sheet srcHnx2 = hnx.getSheet(SHEET_HNX_DETAIL);
            if (srcHnx1 == null || srcHnx2 == null) {
                throw new IOException("File HNX phải có đủ 2 sheet '" + SHEET_HNX_SUMMARY
                        + "' và '" + SHEET_HNX_DETAIL + "'");
            }

            XSSFSheet hnx1 = copyDataSheet(srcHnx1, wb, SHEET_HNX_SUMMARY);
            XSSFSheet hnx2 = copyDataSheet(srcHnx2, wb, SHEET_HNX_DETAIL);

            // Sheet "Variance" — optional. Copy vào output để giữ context cho row
            // GTCG TKC (data đã được fill tĩnh, nhưng sheet này cho user thấy nguồn).
            Sheet srcVariance = hnx.getSheet(SHEET_VARIANCE);
            if (srcVariance != null) {
                copyDataSheet(srcVariance, wb, SHEET_VARIANCE);
            }

            // Trích xuất "1 điểm / tháng" cho chart 2: ghi vào cột W (ngày 1) + X (lãi suất)
            MonthlySampling monthly = writeMonthlySamples(hnx2);

            XSSFSheet rs = wb.getSheet("Báo cáo");
            if (rs == null) throw new IOException("Template thiếu sheet 'Báo cáo'");

            // Fill bảng "KẾT QUẢ ĐẤU THẦU TRONG TUẦN" (rows 17-27 of Báo cáo)
            fillWeeklyResults(rs, hnx2);

            // Fill row "GTCG TKC" trong section "II. DANH MỤC SỔ NGÂN HÀNG"
            // từ named ranges (Book_GTCG_TKC, Face_GTCG_TKC, SDBQ_GTCG_TKC, SDBQ_NPT,
            // Amt_invested) — định nghĩa trong sheet "Variance" của file HNX upload.
            fillGtcgTkcRow(hnx, rs);

            // Fill "Ngày báo cáo" (Q3) = ngày phiên đấu thầu mới nhất
            Date latestDate = findMaxDate(hnx2, 6);
            fillReportDate(rs, latestDate);

            // Fill section "4. Tình hình sử dụng GTCG" (SBV/VSD) từ Variance
            fillGtcgUsageSection(hnx.getSheet(SHEET_VARIANCE), rs);

            // Xóa placeholder text "Bieudo1" / "Bieudo2"
            clearCell(rs, 7, 1);   // B8
            clearCell(rs, 7, 10);  // K8

            XSSFDrawing drawing = rs.createDrawingPatriarch();

            // Chart 1 (Bar) — chiếm trọn merged region B8:J15
            //   col1=1 (B), row1=7 (8 1-based) → col2=10 (kết thúc trước cột K), row2=15 (kết thúc trước row 16)
            XSSFClientAnchor anchor1 = drawing.createAnchor(0, 0, 0, 0, 1, 7, 10, 15);
            XSSFChart chart1 = drawing.createChart(anchor1);
            buildBarChart(chart1, hnx1);

            // Chart 2 (Line) — chiếm trọn merged region K8:S15
            //   col1=10 (K), row1=7 → col2=19 (kết thúc trước cột T), row2=15
            XSSFClientAnchor anchor2 = drawing.createAnchor(0, 0, 0, 0, 10, 7, 19, 15);
            XSSFChart chart2 = drawing.createChart(anchor2);
            buildLineChart(chart2, hnx2, monthly);

            wb.setActiveSheet(wb.getSheetIndex("Báo cáo"));
            wb.write(bos);
            return bos.toByteArray();
        }
    }

    /* =====================================================================
     *  HELPERS
     * ===================================================================== */

    private void clearCell(Sheet sheet, int rowIdx, int colIdx) {
        Row row = sheet.getRow(rowIdx);
        if (row == null) return;
        Cell cell = row.getCell(colIdx);
        if (cell != null) cell.setBlank();
    }

    /** Copy values + formulas + column widths từ src sang sheet mới tên targetName trong targetWb. */
    private XSSFSheet copyDataSheet(Sheet src, XSSFWorkbook targetWb, String targetName) {
        int existingIdx = targetWb.getSheetIndex(targetName);
        if (existingIdx >= 0) targetWb.removeSheetAt(existingIdx);
        XSSFSheet target = targetWb.createSheet(targetName);

        XSSFCellStyle dateStyle = targetWb.createCellStyle();
        dateStyle.setDataFormat(targetWb.createDataFormat().getFormat("dd/mm/yyyy"));

        int maxColIdx = 0;
        for (Row srcRow : src) {
            Row tgtRow = target.createRow(srcRow.getRowNum());
            short lastCellNum = srcRow.getLastCellNum();
            if (lastCellNum > maxColIdx) maxColIdx = lastCellNum;
            for (Cell srcCell : srcRow) {
                Cell tgtCell = tgtRow.createCell(srcCell.getColumnIndex());
                copyCellValue(srcCell, tgtCell, dateStyle);
            }
        }
        for (int c = 0; c < Math.min(maxColIdx, 30); c++) {
            try { target.setColumnWidth(c, src.getColumnWidth(c)); } catch (Exception ignored) {}
        }
        return target;
    }

    private void copyCellValue(Cell src, Cell tgt, XSSFCellStyle dateStyle) {
        switch (src.getCellType()) {
            case STRING -> tgt.setCellValue(src.getStringCellValue());
            case NUMERIC -> {
                if (DateUtil.isCellDateFormatted(src)) {
                    tgt.setCellValue(src.getDateCellValue());
                    tgt.setCellStyle(dateStyle);
                } else {
                    tgt.setCellValue(src.getNumericCellValue());
                }
            }
            case BOOLEAN -> tgt.setCellValue(src.getBooleanCellValue());
            case FORMULA -> {
                // Ưu tiên cached value để tránh formula bị broken khi sheet
                // tham chiếu external workbook (vd Variance!C* trỏ tới [1]!Crystal...).
                // Nếu cell có cached numeric → ghi numeric; cached string → ghi string;
                // không có cached value mới fallback sang setCellFormula.
                CellType cached = src.getCachedFormulaResultType();
                boolean written = false;
                try {
                    if (cached == CellType.NUMERIC) {
                        if (DateUtil.isCellDateFormatted(src)) {
                            tgt.setCellValue(src.getDateCellValue());
                            tgt.setCellStyle(dateStyle);
                        } else {
                            tgt.setCellValue(src.getNumericCellValue());
                        }
                        written = true;
                    } else if (cached == CellType.STRING) {
                        tgt.setCellValue(src.getStringCellValue());
                        written = true;
                    } else if (cached == CellType.BOOLEAN) {
                        tgt.setCellValue(src.getBooleanCellValue());
                        written = true;
                    }
                } catch (Exception ignored) {}
                if (!written) {
                    try { tgt.setCellFormula(src.getCellFormula()); }
                    catch (Exception ignored) {}
                }
            }
            default -> {}
        }
    }

    /* =====================================================================
     *  MONTHLY SAMPLING (cho chart 2 — 1 điểm/tháng)
     * ===================================================================== */

    /** Output của {@link #writeMonthlySamples}: vị trí dòng cuối + min/max lãi suất để set Y-axis. */
    private static class MonthlySampling {
        final int lastRowIdx;   // 0-based, dòng cuối cùng có data trong W:X
        final double yAxisMin;  // min Y axis (floor về step 0.5, trừ thêm 0.5)
        final double yAxisMax;  // max Y axis (ceil về step 0.5)
        MonthlySampling(int last, double min, double max) {
            this.lastRowIdx = last; this.yAxisMin = min; this.yAxisMax = max;
        }
    }

    /**
     * Quét toàn bộ "HNX chi tiết" (cột H = ngày, cột S = lãi suất), gom theo (năm, tháng),
     * mỗi tháng giữ phiên đấu thầu có ngày sớm nhất trong tháng. Ghi kết quả vào:
     *   - Cột W (idx 22): ngày 1 của tháng (vd: 1/8/2025)
     *   - Cột X (idx 23): lãi suất của phiên được pick
     *
     * Đồng thời tính min/max cho Y-axis của chart 2 với rule:
     *   - Major unit (step) = 0.5
     *   - yMin = floor(minRate / 0.5) * 0.5 - 0.5  (vd: minRate=2.77 → yMin=2.0; minRate=2.0 → yMin=1.5)
     *   - yMax = ceil (maxRate / 0.5) * 0.5
     */
    private MonthlySampling writeMonthlySamples(XSSFSheet hnx2) {
        // (year, month) -> [earliestDay, rate]
        Map<YearMonth, int[]> earliestDay = new HashMap<>();
        Map<YearMonth, Double> rateByMonth = new TreeMap<>();

        int lastRow = hnx2.getLastRowNum();
        for (int r = 1; r <= lastRow; r++) {
            Row row = hnx2.getRow(r);
            if (row == null) continue;
            Cell hCell = row.getCell(7);   // H = ngày phát hành
            Cell sCell = row.getCell(18);  // S = lãi suất trúng thầu
            if (hCell == null || sCell == null) continue;
            if (hCell.getCellType() != CellType.NUMERIC || !DateUtil.isCellDateFormatted(hCell)) continue;
            double rate;
            try { rate = sCell.getNumericCellValue(); } catch (Exception e) { continue; }

            Date d = hCell.getDateCellValue();
            LocalDate ld = d.toInstant().atZone(ZoneId.systemDefault()).toLocalDate();
            YearMonth ym = YearMonth.from(ld);
            int day = ld.getDayOfMonth();

            int[] cur = earliestDay.get(ym);
            if (cur == null || day < cur[0]) {
                earliestDay.put(ym, new int[]{day});
                rateByMonth.put(ym, rate);
            }
        }

        // Header W1, X1
        Row hdr = hnx2.getRow(0);
        if (hdr == null) hdr = hnx2.createRow(0);
        ensureCell(hdr, 22).setCellValue("Ngày 1 hàng tháng");
        ensureCell(hdr, 23).setCellValue("Lãi suất (%/năm)");

        XSSFCellStyle dateStyle = hnx2.getWorkbook().createCellStyle();
        dateStyle.setDataFormat(hnx2.getWorkbook().createDataFormat().getFormat("d/m/yy"));

        int rowIdx = 1;
        double minRate = Double.POSITIVE_INFINITY;
        double maxRate = Double.NEGATIVE_INFINITY;
        for (Map.Entry<YearMonth, Double> e : rateByMonth.entrySet()) {
            Row row = hnx2.getRow(rowIdx);
            if (row == null) row = hnx2.createRow(rowIdx);
            // W: ngày 1 của tháng
            LocalDate firstOfMonth = e.getKey().atDay(1);
            Date d1 = Date.from(firstOfMonth.atStartOfDay(ZoneId.systemDefault()).toInstant());
            Cell wCell = ensureCell(row, 22);
            wCell.setCellValue(d1);
            wCell.setCellStyle(dateStyle);
            // X: rate
            double rate = e.getValue();
            ensureCell(row, 23).setCellValue(rate);
            if (rate < minRate) minRate = rate;
            if (rate > maxRate) maxRate = rate;
            rowIdx++;
        }
        int lastIdx = rowIdx - 1;
        if (lastIdx < 1 || !Double.isFinite(minRate) || !Double.isFinite(maxRate)) {
            // Không có data → fallback range (Excel sẽ auto-scale)
            return new MonthlySampling(lastIdx, 0d, 1d);
        }
        // Round về step 0.5: floor(min/0.5)*0.5 - 0.5  ;  ceil(max/0.5)*0.5
        double yMin = Math.floor(minRate * 2.0) / 2.0 - 0.5;
        double yMax = Math.ceil(maxRate * 2.0) / 2.0;
        if (yMax <= yMin) yMax = yMin + 0.5; // safety
        return new MonthlySampling(lastIdx, yMin, yMax);
    }

    private Cell ensureCell(Row row, int colIdx) {
        Cell c = row.getCell(colIdx);
        if (c == null) c = row.createCell(colIdx);
        return c;
    }

    private Row ensureRow(Sheet sheet, int rowIdx) {
        Row r = sheet.getRow(rowIdx);
        if (r == null) r = sheet.createRow(rowIdx);
        return r;
    }

    /* =====================================================================
     *  KẾT QUẢ ĐẤU THẦU TRONG TUẦN (rows 17-27 sheet "Báo cáo")
     * ===================================================================== */

    /**
     * Fill các ô trong section "KẾT QUẢ ĐẤU THẦU TRONG TUẦN" — TẤT CẢ data đều
     * lấy từ sheet "HNX chi tiết" (HNX summary sheet không được dùng ở section này;
     * nó chỉ phục vụ bar chart phía trên).
     *   - Q18 = ngày phiên đấu thầu mới nhất (max của "HNX chi tiết"!G).
     *   - Danh sách kỳ hạn (col B) lấy từ "HNX chi tiết"!F distinct, sort tăng dần
     *     theo số năm; col B hiển thị dạng "NY" (vd "10 Năm" → "10Y").
     *   - Cột E (KL trúng thầu/KL gọi thầu), H (LS đấu thầu thấp nhất = min cột T),
     *     K (LS đấu thầu cao nhất = max cột U), N (LS trúng thầu phiên gần nhất =
     *     max cột S) đều aggregate các row "HNX chi tiết" có G == latestSession
     *     AND F == kỳ hạn:
     *       trúng thầu = SUM(L) + SUM(P), gọi thầu = SUM(J) + SUM(N).
     *   - Cột Q (LS trúng thầu phiên gần nhất TRƯỚC `latest`) lấy từ "HNX chi tiết":
     *     với mỗi kỳ hạn, lấy rate (cột S) của row có G &lt; latest lớn nhất và S != 0.
     *     Nếu kỳ hạn không có phiên nào trước `latest` → "-".
     */
    private void fillWeeklyResults(XSSFSheet baoCao, XSSFSheet hnx2) {
        XSSFWorkbook wb = baoCao.getWorkbook();

        // 1. Q18: ngày phiên đấu thầu mới nhất (max của cột G - idx 6 - sheet "HNX chi tiết")
        Date latest = findMaxDate(hnx2, 6);
        Row r18 = ensureRow(baoCao, 17);
        Cell q18 = ensureCell(r18, 16);
        XSSFCellStyle dateStyle = wb.createCellStyle();
        dateStyle.setDataFormat(wb.createDataFormat().getFormat("dd/mm/yyyy"));
        if (latest != null) {
            q18.setCellValue(latest);
            q18.setCellStyle(dateStyle);
        } else {
            q18.setCellValue("-");
        }

        // 2. Build map: kỳ hạn → rate của phiên gần nhất TRƯỚC ngày `latest`
        //    (lấy từ "HNX chi tiết": G < latest AND S != 0).
        Map<String, Double> prevSessionRates = buildPreviousSessionRates(hnx2, latest);

        // 3. Build map: kỳ hạn → [KL trúng thầu, KL gọi thầu, minT, maxU, maxS] cho phiên gần nhất
        //    (chỉ tính các row "HNX chi tiết" có G == latest AND F == kỳ hạn)
        Map<String, double[]> latestSessionVolumes = aggregateLatestSessionVolumes(hnx2, latest);

        // 4. Danh sách kỳ hạn = distinct "HNX chi tiết"!F, sort tăng dần theo số năm
        List<String> kyHanList = collectDistinctKyHan(hnx2);

        // Template có sẵn 2 row đã merge (B23:D23, B24:D24, ...). Nếu cần nhiều hơn
        // 2 kỳ hạn, shift các row bên dưới (gồm section "II. DANH MỤC SỔ NGÂN HÀNG"
        // tại row 26 và toàn bộ phần dưới) xuống `extra` row, rồi clone merge regions
        // + cell styles từ row 23 sang các row mới chèn vào.
        int firstDataRow = 22;        // 0-based, row 23 trong Excel
        int originalCapacity = 2;     // 2 row template-prepared: row 23, 24
        int needed = kyHanList.size();

        if (needed > originalCapacity) {
            int extra = needed - originalCapacity;
            int shiftFromIdx = firstDataRow + originalCapacity;        // idx 24 = row 25
            int lastRow = baoCao.getLastRowNum();
            if (shiftFromIdx <= lastRow) {
                baoCao.shiftRows(shiftFromIdx, lastRow, extra);
            }
            // Tạo `extra` row mới với merge regions + styles giống row template (idx 22)
            for (int i = 0; i < extra; i++) {
                cloneRowStructure(baoCao, firstDataRow, shiftFromIdx + i);
            }
        }

        int written = 0;
        for (String kyHanName : kyHanList) {
            int tplRowIdx = firstDataRow + written;
            Row tplRow = ensureRow(baoCao, tplRowIdx);
            written++;

            // B (idx 1): tên kỳ hạn — format "NY" (vd: "10 Năm" → "10Y")
            ensureCell(tplRow, 1).setCellValue(toShortKyHan(kyHanName));

            double[] vol = latestSessionVolumes.get(kyHanName);

            // E (idx 4): "{trungThau_ty}/{goiThau_ty}" — chỉ tính phiên gần nhất:
            //   KL trúng thầu = SUM(L + P) (GT trúng thầu + GT trúng thầu phát hành thêm)
            //   KL gọi thầu   = SUM(J + N) (GT gọi thầu  + GT gọi thầu phát hành thêm)
            // trên các row "HNX chi tiết" có G == latest AND F == kỳ hạn.
            double trungSession = vol != null ? vol[0] : 0;
            double goiSession = vol != null ? vol[1] : 0;
            String ratio = (trungSession == 0 && goiSession == 0) ? "-"
                    : formatRatio(trungSession / 1e9, goiSession / 1e9);
            ensureCell(tplRow, 4).setCellValue(ratio);

            // H (idx 7) = min cột T (LS đăng ký thấp nhất),
            // K (idx 10) = max cột U (LS đăng ký cao nhất),
            // cùng filter (latestSession + kỳ hạn).
            double minT = (vol != null && vol[2] != Double.POSITIVE_INFINITY) ? vol[2] : 0;
            double maxU = (vol != null && vol[3] != Double.NEGATIVE_INFINITY) ? vol[3] : 0;
            if (minT > 0) ensureCell(tplRow, 7).setCellValue(minT);
            else ensureCell(tplRow, 7).setCellValue("-");
            if (maxU > 0) ensureCell(tplRow, 10).setCellValue(maxU);
            else ensureCell(tplRow, 10).setCellValue("-");

            // N (idx 13): LS trúng thầu phiên gần nhất = max cột S (idx 18) trên
            // các row "HNX chi tiết" có G == latest AND F == kỳ hạn.
            double maxS = (vol != null && vol[4] != Double.NEGATIVE_INFINITY) ? vol[4] : 0;
            if (maxS > 0) ensureCell(tplRow, 13).setCellValue(maxS);
            else ensureCell(tplRow, 13).setCellValue("-");

            // Q (idx 16): LS trúng thầu phiên gần nhất TRƯỚC `latest` (G < latest AND S != 0).
            // Độc lập với cột N — kể cả khi kỳ hạn không có phiên vào latest, vẫn lấy
            // rate của phiên gần nhất trong lịch sử của kỳ hạn đó.
            Double prevRate = prevSessionRates.get(kyHanName);
            if (prevRate != null && prevRate > 0) {
                ensureCell(tplRow, 16).setCellValue(prevRate);
            } else {
                ensureCell(tplRow, 16).setCellValue("-");
            }
        }

        // Nếu số kỳ hạn ít hơn originalCapacity (2), blank các row template còn dư.
        // KHÔNG đụng các row bên dưới row 24 — đó là section II hoặc gap.
        for (int i = written; i < originalCapacity; i++) {
            int rowIdx = firstDataRow + i;
            Row r = baoCao.getRow(rowIdx);
            if (r == null) continue;
            for (int col : new int[]{1, 4, 7, 10, 13, 16}) {
                Cell c = r.getCell(col);
                if (c != null) c.setBlank();
            }
        }
    }

    /**
     * Sao chép cấu trúc 1 row template (merge regions, row height, cell styles) sang
     * 1 row mới. Dùng sau khi {@link XSSFSheet#shiftRows(int, int, int)} để khôi phục
     * styling cho các row chèn vào giữa bảng "KẾT QUẢ ĐẤU THẦU TRONG TUẦN".
     */
    private void cloneRowStructure(XSSFSheet sheet, int srcRowIdx, int dstRowIdx) {
        Row srcRow = sheet.getRow(srcRowIdx);
        Row dstRow = sheet.getRow(dstRowIdx);
        if (dstRow == null) dstRow = sheet.createRow(dstRowIdx);

        // Row height
        if (srcRow != null && srcRow.getHeight() != -1) {
            dstRow.setHeight(srcRow.getHeight());
        }

        // Cell styles (copy reference — cùng workbook nên share style là OK)
        if (srcRow != null) {
            for (Cell srcCell : srcRow) {
                int col = srcCell.getColumnIndex();
                Cell dstCell = dstRow.getCell(col);
                if (dstCell == null) dstCell = dstRow.createCell(col);
                CellStyle style = srcCell.getCellStyle();
                if (style != null) dstCell.setCellStyle(style);
            }
        }

        // Merge regions của srcRow (chỉ những merge nằm gọn trong 1 row)
        List<CellRangeAddress> srcMerges = new ArrayList<>();
        for (CellRangeAddress mr : sheet.getMergedRegions()) {
            if (mr.getFirstRow() == srcRowIdx && mr.getLastRow() == srcRowIdx) {
                srcMerges.add(mr);
            }
        }
        for (CellRangeAddress mr : srcMerges) {
            CellRangeAddress dst = new CellRangeAddress(dstRowIdx, dstRowIdx,
                    mr.getFirstColumn(), mr.getLastColumn());
            try {
                sheet.addMergedRegion(dst);
            } catch (IllegalStateException ignored) {
                // Region overlap — đã tồn tại merge khác trên row mới, bỏ qua.
            }
        }
    }

    /**
     * Quét "HNX chi tiết", gom theo kỳ hạn (cột F = idx 5) các row có ngày phiên
     * (cột G = idx 6) trùng với {@code latestSession} (so theo ngày-tháng-năm).
     * Trả về map kỳ hạn → [trungThauTotal, goiThauTotal, minT, maxU, maxS] với:
     *   - idx 0: trungThauTotal = SUM(L + P) — GT trúng thầu + GT trúng thầu phát hành thêm.
     *   - idx 1: goiThauTotal   = SUM(J + N) — GT gọi thầu  + GT gọi thầu phát hành thêm.
     *   - idx 2: minT (LS đăng ký thấp nhất) — min cột T (idx 19), POSITIVE_INFINITY nếu không có data.
     *   - idx 3: maxU (LS đăng ký cao nhất)  — max cột U (idx 20), NEGATIVE_INFINITY nếu không có data.
     *   - idx 4: maxS (LS trúng thầu phiên gần nhất) — max cột S (idx 18), NEGATIVE_INFINITY nếu không có data.
     * Trả về map rỗng nếu {@code latestSession} là null.
     */
    private Map<String, double[]> aggregateLatestSessionVolumes(XSSFSheet hnx2, Date latestSession) {
        Map<String, double[]> result = new HashMap<>();
        if (latestSession == null) return result;
        LocalDate targetDate = latestSession.toInstant().atZone(ZoneId.systemDefault()).toLocalDate();
        int lastRow = hnx2.getLastRowNum();
        for (int r = 1; r <= lastRow; r++) {
            Row row = hnx2.getRow(r);
            if (row == null) continue;
            Cell fCell = row.getCell(5);   // F = Kỳ hạn
            Cell gCell = row.getCell(6);   // G = Ngày TCPH
            if (fCell == null || gCell == null) continue;
            if (fCell.getCellType() != CellType.STRING) continue;
            if (gCell.getCellType() != CellType.NUMERIC || !DateUtil.isCellDateFormatted(gCell)) continue;
            LocalDate rowDate = gCell.getDateCellValue().toInstant().atZone(ZoneId.systemDefault()).toLocalDate();
            if (!rowDate.equals(targetDate)) continue;
            String kh = fCell.getStringCellValue().trim();
            if (kh.isEmpty()) continue;

            double j = parseAmount(row.getCell(9));   // J = GT gọi thầu
            double l = parseAmount(row.getCell(11));  // L = GT trúng thầu
            double n = parseAmount(row.getCell(13));  // N = GT gọi thầu phát hành thêm
            double p = parseAmount(row.getCell(15));  // P = GT trúng thầu phát hành thêm
            double s = parseRate(row.getCell(18));    // S = LS trúng thầu (%/năm)
            double t = parseRate(row.getCell(19));    // T = LS đăng ký thấp nhất
            double u = parseRate(row.getCell(20));    // U = LS đăng ký cao nhất

            double[] cur = result.computeIfAbsent(kh, k ->
                    new double[]{0d, 0d, Double.POSITIVE_INFINITY, Double.NEGATIVE_INFINITY, Double.NEGATIVE_INFINITY});
            cur[0] += (l + p);  // trúng thầu
            cur[1] += (j + n);  // gọi thầu
            if (t > 0 && t < cur[2]) cur[2] = t;
            if (u > 0 && u > cur[3]) cur[3] = u;
            if (s > 0 && s > cur[4]) cur[4] = s;
        }
        return result;
    }

    /** Parse 1 ô lãi suất đơn lẻ. NUMERIC trả thẳng; STRING "4,1" → 4.1; 0 nếu không parse được. */
    private double parseRate(Cell c) {
        if (c == null) return 0;
        switch (c.getCellType()) {
            case NUMERIC: return c.getNumericCellValue();
            case FORMULA:
                try { return c.getNumericCellValue(); } catch (Exception e) { return 0; }
            case STRING:
                String s = c.getStringCellValue();
                if (s == null) return 0;
                s = s.replace(",", ".").replace(" ", "").trim();
                if (s.isEmpty() || "-".equals(s)) return 0;
                try { return Double.parseDouble(s); } catch (Exception e) { return 0; }
            default: return 0;
        }
    }

    /**
     * Quét "HNX chi tiết"!F (idx 5), trả về danh sách kỳ hạn distinct, sort tăng dần theo
     * số năm (vd: "5 Năm", "7 Năm", "10 Năm", "15 Năm", "20 Năm", "30 Năm").
     * Kỳ hạn không parse được số năm sẽ được đẩy về cuối (giữ thứ tự xuất hiện).
     */
    private List<String> collectDistinctKyHan(XSSFSheet hnx2) {
        Set<String> seen = new LinkedHashSet<>();
        int lastRow = hnx2.getLastRowNum();
        for (int r = 1; r <= lastRow; r++) {
            Row row = hnx2.getRow(r);
            if (row == null) continue;
            Cell fCell = row.getCell(5);
            if (fCell == null || fCell.getCellType() != CellType.STRING) continue;
            String v = fCell.getStringCellValue();
            if (v == null) continue;
            v = v.trim();
            if (!v.isEmpty()) seen.add(v);
        }
        List<String> list = new ArrayList<>(seen);
        list.sort(Comparator.comparingInt(this::extractYears).thenComparing(Comparator.naturalOrder()));
        return list;
    }

    /** Parse số năm từ chuỗi "X Năm"; trả về Integer.MAX_VALUE nếu không parse được (đẩy về cuối khi sort). */
    private int extractYears(String kyHanName) {
        if (kyHanName == null) return Integer.MAX_VALUE;
        StringBuilder digits = new StringBuilder();
        for (int i = 0; i < kyHanName.length(); i++) {
            char c = kyHanName.charAt(i);
            if (Character.isDigit(c)) digits.append(c);
            else if (digits.length() > 0) break; // chỉ lấy cụm số đầu tiên
        }
        if (digits.length() == 0) return Integer.MAX_VALUE;
        try { return Integer.parseInt(digits.toString()); } catch (NumberFormatException e) { return Integer.MAX_VALUE; }
    }

    /** Convert "10 Năm" → "10Y"; nếu không có số trong tên thì trả về nguyên chuỗi. */
    private String toShortKyHan(String kyHanName) {
        int years = extractYears(kyHanName);
        if (years == Integer.MAX_VALUE) return kyHanName == null ? "" : kyHanName;
        return years + "Y";
    }

    /**
     * Quét "HNX chi tiết", với mỗi kỳ hạn (cột F = idx 5) tìm phiên gần nhất TRƯỚC
     * {@code latestSession}: rate (cột S = idx 18) của row có ngày phiên (cột G = idx 6)
     * lớn nhất nhưng vẫn STRICTLY &lt; {@code latestSession} (so theo ngày-tháng-năm),
     * và S khác 0. Khi trùng ngày (nhiều mã trái phiếu cùng phiên), giữ rate lớn nhất.
     *
     * Khác với "2nd-latest theo kỳ hạn": nếu kỳ hạn không có phiên vào ngày
     * {@code latestSession}, mọi row của nó đều &lt; latest → vẫn lấy rate của row
     * G lớn nhất (phiên gần nhất của kỳ hạn đó vẫn được tính).
     *
     * Trả về map rỗng nếu {@code latestSession} là null hoặc không có kỳ hạn nào
     * có phiên trước đó.
     */
    private Map<String, Double> buildPreviousSessionRates(XSSFSheet hnx2, Date latestSession) {
        Map<String, Double> result = new HashMap<>();
        if (latestSession == null) return result;
        LocalDate latestDate = latestSession.toInstant().atZone(ZoneId.systemDefault()).toLocalDate();

        // kỳ hạn → (max-date so far, max-rate at that date)
        Map<String, Date> bestDateByKh = new HashMap<>();
        Map<String, Double> bestRateByKh = new HashMap<>();

        int lastRow = hnx2.getLastRowNum();
        for (int r = 1; r <= lastRow; r++) {
            Row row = hnx2.getRow(r);
            if (row == null) continue;
            Cell fCell = row.getCell(5);   // F = Kỳ hạn
            Cell gCell = row.getCell(6);   // G = Ngày TCPH
            Cell sCell = row.getCell(18);  // S = LS trúng thầu
            if (fCell == null || gCell == null || sCell == null) continue;
            if (fCell.getCellType() != CellType.STRING) continue;
            if (gCell.getCellType() != CellType.NUMERIC || !DateUtil.isCellDateFormatted(gCell)) continue;
            double rate = parseRate(sCell);
            if (rate <= 0) continue;                       // S phải != 0
            Date d = gCell.getDateCellValue();
            LocalDate rowDate = d.toInstant().atZone(ZoneId.systemDefault()).toLocalDate();
            if (!rowDate.isBefore(latestDate)) continue;   // G phải < latestSession (strictly)
            String kh = fCell.getStringCellValue().trim();
            if (kh.isEmpty()) continue;

            Date curBest = bestDateByKh.get(kh);
            int cmp = (curBest == null) ? 1 : d.compareTo(curBest);
            if (cmp > 0) {
                bestDateByKh.put(kh, d);
                bestRateByKh.put(kh, rate);
            } else if (cmp == 0) {
                // Trùng ngày → giữ rate lớn nhất
                Double curRate = bestRateByKh.get(kh);
                if (curRate == null || rate > curRate) {
                    bestRateByKh.put(kh, rate);
                }
            }
        }

        result.putAll(bestRateByKh);
        return result;
    }

    /** Tìm ngày lớn nhất trong cột colIdx của sheet (bỏ qua cell không phải date). */
    private Date findMaxDate(XSSFSheet sheet, int colIdx) {
        Date max = null;
        for (Row row : sheet) {
            if (row == null) continue;
            Cell c = row.getCell(colIdx);
            if (c == null || c.getCellType() != CellType.NUMERIC) continue;
            if (!DateUtil.isCellDateFormatted(c)) continue;
            Date d = c.getDateCellValue();
            if (d != null && (max == null || d.after(max))) max = d;
        }
        return max;
    }

    /**
     * Parse VND amount cell. Sheet "HNX" lưu dưới dạng STRING ("8.000.000.000.000" — dùng
     * dấu chấm là thousand-separator) hoặc NUMERIC. Trả về VND.
     */
    private double parseAmount(Cell c) {
        if (c == null) return 0;
        switch (c.getCellType()) {
            case NUMERIC: return c.getNumericCellValue();
            case FORMULA:
                try { return c.getNumericCellValue(); } catch (Exception e) { return 0; }
            case STRING:
                String s = c.getStringCellValue();
                if (s == null || s.isBlank() || "-".equals(s.trim())) return 0;
                // VN format: dot = thousand sep, comma = decimal sep
                s = s.replace(" ", "").replace(" ", "").replace(".", "").replace(",", ".");
                s = s.replaceAll("[^0-9.\\-]", "");
                if (s.isEmpty()) return 0;
                try { return Double.parseDouble(s); } catch (Exception e) { return 0; }
            default: return 0;
        }
    }

    /** Parse "3,3 - 3,9" hoặc "4-4,11" → [low, high]. Trả null nếu không parse được. */
    @SuppressWarnings("unused") // giữ lại làm tham khảo — không còn dùng sau khi cột H/K/N chuyển sang HNX chi tiết
    private double[] parseRatePair(Cell c) {
        if (c == null) return null;
        String s = (c.getCellType() == CellType.STRING) ? c.getStringCellValue() : c.toString();
        if (s == null) return null;
        s = s.replace(' ', ' ').trim();
        if (s.isEmpty()) return null;
        String[] parts = s.split("\\s*-\\s*");
        if (parts.length != 2) return null;
        try {
            double low = Double.parseDouble(parts[0].replace(",", ".").trim());
            double high = Double.parseDouble(parts[1].replace(",", ".").trim());
            return new double[]{low, high};
        } catch (Exception e) {
            return null;
        }
    }

    /** Format hai số tỷ đồng thành "X/Y" với dấu chấm là thousand-separator (locale VN). */
    private String formatRatio(double trungTy, double goiTy) {
        DecimalFormatSymbols syms = DecimalFormatSymbols.getInstance(new Locale("vi", "VN"));
        DecimalFormat fmt = new DecimalFormat("#,###", syms);
        fmt.setMaximumFractionDigits(0);
        return fmt.format(Math.round(trungTy)) + "/" + fmt.format(Math.round(goiTy));
    }

    /* =====================================================================
     *  GTCG TKC ROW (section "II. DANH MỤC SỔ NGÂN HÀNG")
     * ===================================================================== */

    /**
     * Fill các row "GTCG TKC" trong 2 section của "II. DANH MỤC SỔ NGÂN HÀNG":
     *
     * <b>Section "1. Quy mô danh mục"</b> — đọc 4 named values từ sheet "Variance"
     * của file HNX input:
     *   - E (Giá trị ghi sổ)              = Book_GTCG_TKC
     *   - H (Giá trị mệnh giá)            = Face_GTCG_TKC
     *   - K (Tỷ lệ so với nợ phải trả)    = SDBQ_GTCG_TKC / SDBQ_NPT
     *   - N (Doanh số đầu tư ròng 2026)   = Amt_invested
     *
     * <b>Section "2. Hiệu quả danh mục"</b>:
     *   - E (Lợi suất bình quân)         = Port_Yield
     *   - N (Duration)                   = Port_MD
     *   - Q (Lợi nhuận chưa thực hiện)   = UnrealizedPL_GTCG_TKC
     *
     * Row "GTCG TKC" trong từng section được tìm qua {@link #findRowInSection},
     * vì label trùng nhau và position phụ thuộc {@code shiftRows} của bảng kỳ hạn.
     * Named range không resolve được → ô tương ứng = "-".
     */
    private void fillGtcgTkcRow(XSSFWorkbook hnx, XSSFSheet baoCao) {
        // --- Section 1: Quy mô danh mục ---
        Double book = readNamedRangeValue(hnx, "Book_GTCG_TKC");
        Double face = readNamedRangeValue(hnx, "Face_GTCG_TKC");
        Double sdbqGtcg = readNamedRangeValue(hnx, "SDBQ_GTCG_TKC");
        Double sdbqNpt = readNamedRangeValue(hnx, "SDBQ_NPT");
        Double amtInvested = readNamedRangeValue(hnx, "Amt_invested");

        int rowIdx1 = findRowInSection(baoCao, "1. Quy mô danh mục", "GTCG TKC");
        if (rowIdx1 >= 0) {
            Row row = ensureRow(baoCao, rowIdx1);
            writeNumericOrDash(row, 4, book);   // E
            writeNumericOrDash(row, 7, face);   // H
            Double ratio = (sdbqGtcg != null && sdbqNpt != null && sdbqNpt != 0d)
                    ? (sdbqGtcg / sdbqNpt) : null;
            writeNumericOrDash(row, 10, ratio); // K
            writeNumericOrDash(row, 13, amtInvested); // N
        }

        // --- Section 2: Hiệu quả danh mục ---
        Double portYield = readNamedRangeValue(hnx, "Port_Yield");
        Double portMd = readNamedRangeValue(hnx, "Port_MD");
        Double unrealizedPl = readNamedRangeValue(hnx, "UnrealizedPL_GTCG_TKC");

        int rowIdx2 = findRowInSection(baoCao, "2. Hiệu quả danh mục", "GTCG TKC");
        if (rowIdx2 >= 0) {
            Row row = ensureRow(baoCao, rowIdx2);
            writeNumericOrDash(row, 4, portYield);     // E (Lợi suất bình quân)
            writeNumericOrDash(row, 13, portMd);       // N (Duration)
            writeNumericOrDash(row, 16, unrealizedPl); // Q (Lợi nhuận chưa thực hiện)
        }
    }

    /** Tìm row đầu tiên có giá trị cột B (idx 1) bằng {@code marker}. -1 nếu không có. */
    private int findRowByColB(XSSFSheet sheet, String marker) {
        return findRowByColBAfter(sheet, marker, 0);
    }

    /** Tìm row đầu tiên có cột B (idx 1) bằng {@code marker} mà rowNum &ge; {@code fromRowIdx}. */
    private int findRowByColBAfter(XSSFSheet sheet, String marker, int fromRowIdx) {
        for (Row row : sheet) {
            if (row == null || row.getRowNum() < fromRowIdx) continue;
            Cell c = row.getCell(1);
            if (c == null || c.getCellType() != CellType.STRING) continue;
            if (marker.equals(c.getStringCellValue().trim())) return row.getRowNum();
        }
        return -1;
    }

    /**
     * Tìm row có cột B bằng {@code marker} nằm SAU section header {@code sectionHeader}
     * (cũng so theo cột B). Dùng để định vị các row có label trùng nhau giữa nhiều
     * section (vd "GTCG TKC" xuất hiện cả ở "1. Quy mô danh mục" và "2. Hiệu quả
     * danh mục"). Trả -1 nếu không tìm thấy.
     */
    private int findRowInSection(XSSFSheet sheet, String sectionHeader, String marker) {
        int sectionStart = findRowByColB(sheet, sectionHeader);
        if (sectionStart < 0) return -1;
        return findRowByColBAfter(sheet, marker, sectionStart + 1);
    }

    
    private Double readNamedRangeValue(XSSFWorkbook wb, String name) {
        // Strategy 1: defined name
        Name n = wb.getName(name);
        if (n != null) {
            try {
                AreaReference ar = new AreaReference(n.getRefersToFormula(), wb.getSpreadsheetVersion());
                CellReference[] cells = ar.getAllReferencedCells();
                if (cells.length > 0) {
                    CellReference cr = cells[0];
                    Sheet sheet = wb.getSheet(cr.getSheetName());
                    if (sheet != null) {
                        Row row = sheet.getRow(cr.getRow());
                        if (row != null) {
                            Double v = readCellAsDouble(row.getCell(cr.getCol()));
                            if (v != null) return v;
                        }
                    }
                }
            } catch (Exception ignored) {
                // fall through to fallback
            }
        }
        Sheet variance = wb.getSheet("Variance");
        if (variance == null) return null;

        // Strategy 2: row có A == B == name (deterministic cho Port_* metrics).
        for (Row row : variance) {
            if (row == null) continue;
            Cell aCell = row.getCell(0);  // A
            Cell bCell = row.getCell(1);  // B
            if (aCell == null || bCell == null) continue;
            if (aCell.getCellType() != CellType.STRING || bCell.getCellType() != CellType.STRING) continue;
            if (!name.equals(aCell.getStringCellValue().trim())) continue;
            if (!name.equals(bCell.getStringCellValue().trim())) continue;
            Double v = readCellAsDouble(row.getCell(2));  // C
            if (v != null) return v;
        }

        // Strategy 3: LAST B-only match (cho các tên chỉ xuất hiện 1 lần).
        Double lastValue = null;
        for (Row row : variance) {
            if (row == null) continue;
            Cell label = row.getCell(1);  // B
            if (label == null || label.getCellType() != CellType.STRING) continue;
            if (!name.equals(label.getStringCellValue().trim())) continue;
            Double v = readCellAsDouble(row.getCell(2));  // C
            if (v != null) lastValue = v;
        }
        return lastValue;
    }

    /** Đọc cell thành Double; trả null nếu không có giá trị numeric. */
    private Double readCellAsDouble(Cell cell) {
        if (cell == null) return null;
        switch (cell.getCellType()) {
            case NUMERIC: return cell.getNumericCellValue();
            case FORMULA:
                try { return cell.getNumericCellValue(); }   // cached value
                catch (Exception e) { return null; }
            case STRING:
                String s = cell.getStringCellValue();
                if (s == null) return null;
                s = s.trim();
                if (s.isEmpty() || "-".equals(s)) return null;
                // VN format: dot là thousand sep, comma là decimal
                String norm = s.replace(" ", "").replace(" ", "")
                        .replace(".", "").replace(",", ".");
                norm = norm.replaceAll("[^0-9.\\-]", "");
                if (norm.isEmpty()) return null;
                try { return Double.parseDouble(norm); } catch (Exception e) { return null; }
            default: return null;
        }
    }

    /** Ghi value vào cell (giữ nguyên cell style). Nếu value null → ghi "-". */
    private void writeNumericOrDash(Row row, int colIdx, Double value) {
        Cell cell = ensureCell(row, colIdx);
        if (value == null) cell.setCellValue("-");
        else cell.setCellValue(value);
    }

    /* =====================================================================
     *  NGÀY BÁO CÁO (Q3)
     * ===================================================================== */

    /**
     * Set ô "Ngày báo cáo" = ngày phiên đấu thầu mới nhất.
     * Template: Row 3 (0-based idx 2), cột Q (idx 16).
     * Row này không bị shiftRows nên có thể hardcode idx.
     */
    private void fillReportDate(XSSFSheet baoCao, Date latestDate) {
        if (latestDate == null) return;
        XSSFWorkbook wb = baoCao.getWorkbook();
        XSSFCellStyle dateStyle = wb.createCellStyle();
        dateStyle.setDataFormat(wb.createDataFormat().getFormat("dd/mm/yyyy"));
        Row r = ensureRow(baoCao, 2);   // Row 3, 1-based → idx 2
        Cell cell = ensureCell(r, 16);  // col Q = idx 16
        cell.setCellValue(latestDate);
        cell.setCellStyle(dateStyle);
    }

    /* =====================================================================
     *  TÌNH HÌNH SỬ DỤNG GTCG (Section 4)
     * ===================================================================== */

    /**
     * Fill section "4. Tình hình sử dụng GTCG" trong sheet Báo cáo.
     *
     * Layout trong template (sau shiftRows, row numbers không cố định):
     *   Tại SBV:  + Chưa sử dụng: [col G]    + OMO: [col P]
     *                                          + Cầm cố tại SBV: [col P] (row kế tiếp)
     *   Tại VSD:  + Chưa sử dụng: [col G]    + Repo: [col P]
     *                                          + Cầm cố tại TCTD khác: [col P] (row kế tiếp)
     *
     * Giá trị lấy từ sheet Variance của HNX file:
     *   - "SBV" section (col A = "SBV" header): Chưa sử dụng, OMO, các pledge items còn lại
     *   - "VSD" section (col A = "VSD" header): Chưa sử dụng, Repo, Cầm cố Agri
     */
    private void fillGtcgUsageSection(Sheet variance, XSSFSheet baoCao) {
        if (variance == null) return;

        // Đọc SBV section (từ row có col A = "SBV" đến row có col A = "VSD")
        int sbvHeaderRow = findRowByColAValue(variance, "SBV");
        int vsdHeaderRow = findRowByColAValue(variance, "VSD");

        Map<String, Double> sbvValues = readVarianceSection(variance, sbvHeaderRow + 1,
                vsdHeaderRow > sbvHeaderRow ? vsdHeaderRow : variance.getLastRowNum() + 1);
        Map<String, Double> vsdValues = readVarianceSection(variance, vsdHeaderRow + 1,
                variance.getLastRowNum() + 1);

        // SBV Cầm cố = tổng tất cả items trong SBV section trừ "OMO" và "Chưa sử dụng"
        double sbvCamCo = 0;
        for (Map.Entry<String, Double> e : sbvValues.entrySet()) {
            if (!"OMO".equals(e.getKey()) && !"Chưa sử dụng".equals(e.getKey())) {
                sbvCamCo += e.getValue();
            }
        }

        // VSD Cầm cố = "Cầm cố Agri" (tên trong Variance) = Cầm cố tại TCTD khác
        double vsdCamCo = 0;
        for (Map.Entry<String, Double> e : vsdValues.entrySet()) {
            if (!"Repo".equals(e.getKey()) && !"Chưa sử dụng".equals(e.getKey())) {
                vsdCamCo += e.getValue();
            }
        }

        // Tìm rows trong Báo cáo sheet (dynamic — có thể bị shift)
        int sbvRowIdx = findRowByColBAfter(baoCao, "Tại SBV:", 0);
        int vsdRowIdx = findRowByColBAfter(baoCao, "Tại VSD:", 0);
        if (sbvRowIdx < 0 || vsdRowIdx < 0) return;

        // Tại SBV row: col G (idx 6) = Chưa sử dụng, col P (idx 15) = OMO
        Row sbvRow = ensureRow(baoCao, sbvRowIdx);
        writeNumericOrDash(sbvRow, 6,  sbvValues.get("Chưa sử dụng"));
        writeNumericOrDash(sbvRow, 15, sbvValues.get("OMO"));

        // Row kế tiếp sau SBV row: col P (idx 15) = Cầm cố tại SBV
        Row sbvCfRow = ensureRow(baoCao, sbvRowIdx + 1);
        ensureCell(sbvCfRow, 15).setCellValue(sbvCamCo > 0 ? sbvCamCo : 0);

        // Tại VSD row: col G (idx 6) = Chưa sử dụng, col P (idx 15) = Repo
        Row vsdRow = ensureRow(baoCao, vsdRowIdx);
        writeNumericOrDash(vsdRow, 6,  vsdValues.get("Chưa sử dụng"));
        writeNumericOrDash(vsdRow, 15, vsdValues.get("Repo"));

        // Row kế tiếp sau VSD row: col P (idx 15) = Cầm cố tại TCTD khác
        Row vsdCfRow = ensureRow(baoCao, vsdRowIdx + 1);
        ensureCell(vsdCfRow, 15).setCellValue(vsdCamCo > 0 ? vsdCamCo : 0);
    }

    /**
     * Tìm row đầu tiên trong sheet có cột A (idx 0) bằng {@code value}.
     * Trả -1 nếu không tìm thấy.
     */
    private int findRowByColAValue(Sheet sheet, String value) {
        for (Row row : sheet) {
            if (row == null) continue;
            Cell c = row.getCell(0);
            if (c == null || c.getCellType() != CellType.STRING) continue;
            if (value.equals(c.getStringCellValue().trim())) return row.getRowNum();
        }
        return -1;
    }

    /**
     * Đọc tất cả cặp (col B label → col C value) trong khoảng row [fromRow, toRow)
     * của sheet Variance. Bỏ qua row không có col B string hoặc col C numeric.
     */
    private Map<String, Double> readVarianceSection(Sheet variance, int fromRow, int toRow) {
        Map<String, Double> result = new HashMap<>();
        for (int r = fromRow; r < toRow; r++) {
            Row row = variance.getRow(r);
            if (row == null) continue;
            Cell bCell = row.getCell(1);
            if (bCell == null || bCell.getCellType() != CellType.STRING) continue;
            String label = bCell.getStringCellValue();
            if (label == null || label.isBlank()) continue;
            Double val = readCellAsDouble(row.getCell(2));
            if (val != null) result.put(label.trim(), val);
        }
        return result;
    }

    /* =====================================================================
     *  CHART BUILDERS
     * ===================================================================== */

    /** Bar chart: 'HNX'!$M$2:$M$7 (kỳ hạn) – 'HNX'!$N$2:$N$7 (giá trị trúng thầu, tỷ đồng). */
    private void buildBarChart(XSSFChart chart, XSSFSheet dataSheet) {
        // Tắt auto-title (title đã có ở cell B7 trong template)
        chart.getCTChart().addNewAutoTitleDeleted().setVal(true);

        XDDFCategoryAxis bottom = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis left = chart.createValueAxis(AxisPosition.LEFT);
        left.setVisible(false);
        left.setCrossBetween(AxisCrossBetween.BETWEEN);

        int lastRowIdx = Math.min(6, dataSheet.getLastRowNum());
        XDDFDataSource<String> categories = XDDFDataSourcesFactory.fromStringCellRange(
                dataSheet, new CellRangeAddress(1, lastRowIdx, 12, 12));
        XDDFNumericalDataSource<Double> values = XDDFDataSourcesFactory.fromNumericCellRange(
                dataSheet, new CellRangeAddress(1, lastRowIdx, 13, 13));

        XDDFBarChartData barData = (XDDFBarChartData) chart.createData(ChartTypes.BAR, bottom, left);
        barData.setBarDirection(BarDirection.COL);
        barData.setVaryColors(false);
        XDDFBarChartData.Series s = (XDDFBarChartData.Series) barData.addSeries(categories, values);
        s.setTitle("Giá trị trúng thầu", null);

        XDDFShapeProperties props = new XDDFShapeProperties();
        props.setFillProperties(new XDDFSolidFillProperties(XDDFColor.from(CHART_COLOR)));
        s.setShapeProperties(props);

        chart.plot(barData);

        // Data labels phía trên đầu mỗi cột (outEnd, showVal). Số 0 → "-" như mẫu.
        CTBarChart ctBar = chart.getCTChart().getPlotArea().getBarChartArray(0);
        CTBarSer ctSer = ctBar.getSerArray(0);
        CTDLbls dLbls = ctSer.addNewDLbls();
        CTNumFmt dLblFmt = dLbls.addNewNumFmt();
        dLblFmt.setFormatCode("#,##0;(#,##0);\"-\"");
        dLblFmt.setSourceLinked(false);
        dLbls.addNewDLblPos().setVal(STDLblPos.OUT_END);
        dLbls.addNewShowLegendKey().setVal(false);
        dLbls.addNewShowVal().setVal(true);
        dLbls.addNewShowCatName().setVal(false);
        dLbls.addNewShowSerName().setVal(false);
        dLbls.addNewShowPercent().setVal(false);
        dLbls.addNewShowBubbleSize().setVal(false);

        // Bỏ legend (chart đơn series không cần)
        if (chart.getCTChart().isSetLegend()) chart.getCTChart().unsetLegend();
    }

    /**
     * Line chart: 'HNX chi tiết'!$W$2:$W$N (ngày 1 hàng tháng) – 'HNX chi tiết'!$X$2:$X$N (lãi suất %/năm).
     * Data trong cột W:X được sinh bởi {@link #writeMonthlySamples(XSSFSheet)} —
     * mỗi tháng 1 điểm, đã sắp xếp chronological (oldest → newest), dùng làm input cho chart.
     * Y-axis được set min/max theo data (step 0.5) để zoom vào dải lãi suất thực tế.
     */
    private void buildLineChart(XSSFChart chart, XSSFSheet dataSheet, MonthlySampling monthly) {
        chart.getCTChart().addNewAutoTitleDeleted().setVal(true);

        XDDFCategoryAxis bottom = chart.createCategoryAxis(AxisPosition.BOTTOM);
        bottom.setNumberFormat("d/m/yy");
        XDDFValueAxis left = chart.createValueAxis(AxisPosition.LEFT);
        left.setNumberFormat("0.0");
        left.setCrossBetween(AxisCrossBetween.BETWEEN);
        left.setMinimum(monthly.yAxisMin);
        left.setMaximum(monthly.yAxisMax);
        left.setMajorUnit(0.5);

        if (monthly.lastRowIdx < 1) return;
        // W = col 22 (0-based), X = col 23
        XDDFNumericalDataSource<Double> categories = XDDFDataSourcesFactory.fromNumericCellRange(
                dataSheet, new CellRangeAddress(1, monthly.lastRowIdx, 22, 22));
        XDDFNumericalDataSource<Double> values = XDDFDataSourcesFactory.fromNumericCellRange(
                dataSheet, new CellRangeAddress(1, monthly.lastRowIdx, 23, 23));

        XDDFLineChartData lineData = (XDDFLineChartData) chart.createData(ChartTypes.LINE, bottom, left);
        XDDFLineChartData.Series s = (XDDFLineChartData.Series) lineData.addSeries(categories, values);
        s.setTitle("Lãi suất trúng thầu", null);
        s.setSmooth(false);
        s.setMarkerStyle(MarkerStyle.NONE);

        // Style: line màu teal, dày 2pt
        XDDFShapeProperties props = new XDDFShapeProperties();
        XDDFLineProperties line = new XDDFLineProperties();
        line.setFillProperties(new XDDFSolidFillProperties(XDDFColor.from(CHART_COLOR)));
        line.setWidth(2.0);
        props.setLineProperties(line);
        s.setShapeProperties(props);

        chart.plot(lineData);

        if (chart.getCTChart().isSetLegend()) chart.getCTChart().unsetLegend();
    }
}
