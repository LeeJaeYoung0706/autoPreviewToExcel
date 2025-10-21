package org.example;

import javax.swing.SwingUtilities;

public class Main {

    public static void main(String[] args) {

        System.setProperty("awt.useSystemAAFontSettings", "on"); // 안티엘리어싱
        System.setProperty("swing.aatext", "true"); // 폰트 안티엘리어싱 12
        PreviewToExcel previewToExcel = PreviewToExcel.getBuilder().confidenceThreshold(90).build();
        SwingUtilities.invokeLater(() -> new ImagePastePreview(previewToExcel).setVisible(true)); // EDT 에 위임

    }
}