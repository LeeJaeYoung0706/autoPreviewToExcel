package org.example;

import net.sourceforge.tess4j.ITessAPI;
import net.sourceforge.tess4j.ITesseract;
import net.sourceforge.tess4j.Tesseract;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import javax.swing.*;
import java.awt.*;
import java.awt.image.BufferedImage;
import java.io.File;
import java.io.FileOutputStream;
import java.nio.file.Path;
import java.nio.file.Paths;

public class PreviewToExcel {

    private final int confidenceThreshold;

    public PreviewToExcel(PreviewToExcelBuilder builder) {
        this.confidenceThreshold = builder.confidenceThreshold;
    }

    public static PreviewToExcelBuilder getBuilder() {
        return new PreviewToExcelBuilder();
    }

    public static class PreviewToExcelBuilder {

        private final int FIXED_CONFIDENCE_THRESHOLD = 85;
        private Integer confidenceThreshold;

        public PreviewToExcelBuilder() {

        }

        // 임계값 적용
        public PreviewToExcelBuilder confidenceThreshold(Integer confidenceThreshold) {
            this.confidenceThreshold = confidenceThreshold;
            return this;
        }

        //
        public PreviewToExcel build() {

            if (confidenceThreshold == null || confidenceThreshold < 0 || confidenceThreshold > 100) {
                confidenceThreshold = FIXED_CONFIDENCE_THRESHOLD; // 기본값
            }
            return new PreviewToExcel(this);
        }
    }


    public int getConfidenceThreshold() {
        return this.confidenceThreshold;
    }

    /**
     * 현재 미리보기 원본 이미지를 OCR하여 엑셀(xlsx)로 저장.
     * - tessdata는 실행 디렉터리(app/) 하위에 있어야 함: app/tessdata/kor.traineddata 등
     * - 간단 파싱: 줄 단위 → 탭/여러 공백 기준 컬럼 분리
     */
    public void convertPreviewToExcel(BufferedImage source , ImagePastePreview preview) throws Exception {
        if (source == null) throw new IllegalStateException("원본 이미지가 없습니다.");

        // 1) Tesseract 설정
        ITesseract t = new Tesseract();
        Path tess = Paths.get("").toAbsolutePath().resolve("tessdata");
        t.setDatapath(tess.toString());
        t.setLanguage("eng+kor");
        t.setPageSegMode(ITessAPI.TessPageSegMode.PSM_AUTO);

        // 단어 단위 인식
        java.util.List<net.sourceforge.tess4j.Word> words =
                t.getWords(source, ITessAPI.TessPageIteratorLevel.RIL_WORD);
        if (words == null || words.isEmpty()) {
            JOptionPane.showMessageDialog(preview, "인식된 텍스트가 없습니다.");
            return;
        }

        System.out.println(" confidenceThreshold = " + confidenceThreshold);
        // 가독성 & 잡음 제거
        java.util.List<net.sourceforge.tess4j.Word> filtered = words.stream()
                .filter(w -> w.getText() != null && !w.getText().isBlank())
                .filter(w -> w.getConfidence() >= confidenceThreshold) // 정확도 몇으로 조정해야하느가,
                .sorted(java.util.Comparator.comparingInt(w -> w.getBoundingBox().y))
                .toList();

        if (filtered.isEmpty()) {
            JOptionPane.showMessageDialog(preview, "인식된 유효 단어가 없습니다.");
            return;
        }

        // 행(row) 클러스터링 (y축 기준) --------
        // 행 병합 임계값
        double medianH = filtered.stream().mapToInt(w -> w.getBoundingBox().height).sorted()
                .skip(Math.max(0, filtered.size()/2 - 1)).limit(2).average().orElse(20);
        int rowMergeEps = (int)Math.max(8, Math.round(medianH * 0.6));

        java.util.List<java.util.List<net.sourceforge.tess4j.Word>> rows = new java.util.ArrayList<>();
        java.util.List<net.sourceforge.tess4j.Word> current = new java.util.ArrayList<>();
        int lastY = -1;

        for (var w : filtered) {
            int yc = w.getBoundingBox().y + w.getBoundingBox().height/2;
            if (lastY < 0 || Math.abs(yc - lastY) <= rowMergeEps) {
                current.add(w);
            } else {
                rows.add(current.stream()
                        .sorted(java.util.Comparator.comparingInt(a -> a.getBoundingBox().x))
                        .toList());
                current = new java.util.ArrayList<>();
                current.add(w);
            }
            lastY = (lastY < 0) ? yc : (int)Math.round((lastY*0.5) + (yc*0.5)); // 부드럽게 추적
        }
        if (!current.isEmpty()) {
            rows.add(current.stream()
                    .sorted(java.util.Comparator.comparingInt(a -> a.getBoundingBox().x))
                    .toList());
        }

        // 빈/잡음 행 제거(단어 1~2개뿐, 길이 합이 작을 때)
        rows = rows.stream()
                .filter(r -> r.stream().map(net.sourceforge.tess4j.Word::getText)
                        .mapToInt(String::length).sum() >= 3)
                .toList();

        // 열(column) 경계 추정
        java.util.List<Integer> centers = filtered.stream()
                .map(w -> w.getBoundingBox().x + w.getBoundingBox().width/2)
                .sorted().toList();

        // bin 폭: 이미지 폭에 비례(경험치)
        int binWidth = Math.max(20, source.getWidth() / 60);
        java.util.Map<Integer, Integer> hist = new java.util.TreeMap<>();
        for (int xc : centers) {
            int bin = (xc / binWidth) * binWidth;
            hist.put(bin, hist.getOrDefault(bin, 0) + 1);
        }
        // 피크만 남기기(빈도 임계)
        int maxFreq = hist.values().stream().mapToInt(i->i).max().orElse(1);
        int keep = Math.max(2, (int)Math.round(maxFreq * 0.3)); // 30% 이상만 열 후보
        java.util.List<Integer> colBins = hist.entrySet().stream()
                .filter(e -> e.getValue() >= keep)
                .map(java.util.Map.Entry::getKey)
                .sorted()
                .toList();

        // 인접 피크 병합
        java.util.List<Integer> colCenters = new java.util.ArrayList<>();
        for (int b : colBins) {
            if (colCenters.isEmpty() || Math.abs(b - colCenters.get(colCenters.size()-1)) > binWidth) {
                colCenters.add(b);
            }
        }
        int colCount = Math.min(Math.max(2, colCenters.size()), 20); // 상한 20열
        if (colCount < 2) { // 열 추정 실패 → 가로 간격 기반 대체
            // 헤더(첫 행) 기준 큰 공백을 경계로
            var firstRow = rows.get(0);
            java.util.List<Integer> gaps = new java.util.ArrayList<>();
            for (int i=1;i<firstRow.size();i++) {
                int prevRight = firstRow.get(i-1).getBoundingBox().x + firstRow.get(i-1).getBoundingBox().width;
                int curLeft  = firstRow.get(i).getBoundingBox().x;
                gaps.add((prevRight + curLeft)/2);
            }
            colCenters = gaps; // 간단 대체
            colCount = Math.min(Math.max(2, colCenters.size()+1), 20);
        }

        // 행별로 가장 가까운 열에 단어 배치 --------
        XSSFWorkbook wb = new XSSFWorkbook();
        XSSFSheet sheet = wb.createSheet("OCR");

        int rIdx = 0;
        for (var rowWords : rows) {
            String[] cells = new String[colCount];
            java.util.Arrays.fill(cells, "");

            for (var w : rowWords) {
                Rectangle bb = w.getBoundingBox();
                int xCenter = bb.x + bb.width/2;

                // 가장 가까운 열 인덱스
                int best = 0; int bestDist = Integer.MAX_VALUE;
                for (int i=0;i<colCount;i++) {
                    int cx = (i < colCenters.size()) ? colCenters.get(i)
                            : (colCenters.get(colCenters.size()-1) + (i-colCenters.size()+1)*binWidth);
                    int d = Math.abs(xCenter - cx);
                    if (d < bestDist) { bestDist = d; best = i; }
                }
                // 같은 셀에 단어가 여러 개면 공백으로 이어 붙임
                cells[best] = cells[best].isEmpty() ? w.getText() : (cells[best] + " " + w.getText());
            }

            // 엑셀
            XSSFRow row = sheet.createRow(rIdx++);
            for (int c=0;c<colCount;c++) {
                row.createCell(c).setCellValue(cells[c].trim());
            }
        }

        for (int c=0;c<colCount;c++) sheet.autoSizeColumn(c, true);

        // 저장
        JFileChooser saver = new JFileChooser();
        saver.setSelectedFile(new File("ocr_table.xlsx"));
        if (saver.showSaveDialog(preview) == JFileChooser.APPROVE_OPTION) {
            try (FileOutputStream fos = new FileOutputStream(saver.getSelectedFile())) {
                wb.write(fos);
            }
            JOptionPane.showMessageDialog(preview, "저장 완료: " + saver.getSelectedFile().getAbsolutePath());
        }
        wb.close();
    }
}
