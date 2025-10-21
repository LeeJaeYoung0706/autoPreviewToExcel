package org.example;
import javax.imageio.ImageIO;
import javax.swing.*;
import javax.swing.border.EmptyBorder;
import java.awt.*;
import java.awt.datatransfer.*;
import java.awt.event.ComponentAdapter;
import java.awt.event.ComponentEvent;
import java.awt.image.BufferedImage;
import java.io.File;
import java.io.FileOutputStream;
import java.net.URL;

import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.List;

// OCR & Excel
import net.sourceforge.tess4j.ITessAPI;
import net.sourceforge.tess4j.ITesseract;
import net.sourceforge.tess4j.Tesseract;
import org.apache.poi.xssf.usermodel.*;

public class ImagePastePreview  extends JFrame {

    private final JLabel previewLabel = new JLabel("", SwingConstants.CENTER);
    private final JLabel infoLabel = new JLabel("클립보드에서 이미지를 붙여넣기(Ctrl+V) 하세요.");
    private final JScrollPane scroll = new JScrollPane(previewLabel);
    private BufferedImage original;   // 원본 유지
    private boolean fitToWindow = true;

    // === 새로 추가: OCR → XLSX 버튼 ===
    private final JButton ocrToXlsxBtn = new JButton("OCR → XLSX 저장");

    public ImagePastePreview(PreviewToExcel excel) {
        super("이미지 캡쳐 미리보기 (Paste Test)");
        setDefaultCloseOperation(EXIT_ON_CLOSE);
        setSize(900, 600);
        setLocationRelativeTo(null);

        JButton pasteBtn = new JButton("붙여넣기 (Ctrl+V)");
        JButton clearBtn = new JButton("지우기");
        JToggleButton fitBtn = new JToggleButton("창에 맞춤 ON");
        fitBtn.setSelected(true);

        JPanel top = new JPanel(new FlowLayout(FlowLayout.LEFT, 8, 8));
        top.setBorder(new EmptyBorder(4, 8, 4, 8));
        top.add(pasteBtn);
        top.add(clearBtn);
        top.add(fitBtn);
        top.add(ocrToXlsxBtn);
        top.add(Box.createHorizontalStrut(12));
        top.add(infoLabel);

        previewLabel.setOpaque(true);
        previewLabel.setBackground(new Color(245, 247, 250));
        previewLabel.setBorder(BorderFactory.createCompoundBorder(
                BorderFactory.createLineBorder(new Color(220, 223, 230)),
                new EmptyBorder(10, 10, 10, 10)
        ));

        scroll.getViewport().addComponentListener(new ComponentAdapter() {
            @Override public void componentResized(ComponentEvent e) {
                if (fitToWindow) updatePreviewScaled();
            }
        });

        getContentPane().add(top, BorderLayout.NORTH);
        getContentPane().add(scroll, BorderLayout.CENTER);

        pasteBtn.addActionListener(e -> pasteFromClipboard());
        clearBtn.addActionListener(e -> clearImage());
        fitBtn.addActionListener(e -> {
            fitToWindow = fitBtn.isSelected();
            fitBtn.setText(fitToWindow ? "창에 맞춤 ON" : "창에 맞춤 OFF");
            updatePreviewScaled();
        });

        // 새로 추가: 버튼 액션
        ocrToXlsxBtn.addActionListener(e -> {
            if (original == null) {
                JOptionPane.showMessageDialog(this, "이미지가 없습니다. 캡쳐 후 붙여넣기 하세요.");
                return;
            }
            try {
                excel.convertPreviewToExcel(original , this);
            } catch (Exception ex) {
                showError(ex);
            }
        });

        // 복붙용
        InputMap im = getRootPane().getInputMap(JComponent.WHEN_IN_FOCUSED_WINDOW);
        ActionMap am = getRootPane().getActionMap();
        im.put(KeyStroke.getKeyStroke("control V"), "paste");
        am.put("paste", new AbstractAction() {
            @Override public void actionPerformed(java.awt.event.ActionEvent e) {
                pasteFromClipboard();
            }
        });

        // DnD
        setTransferHandler(new TransferHandler() {
            @Override public boolean canImport(TransferSupport support) {
                return support.isDataFlavorSupported(DataFlavor.imageFlavor) ||
                        support.isDataFlavorSupported(DataFlavor.javaFileListFlavor) ||
                        support.isDataFlavorSupported(DataFlavor.stringFlavor);
            }
            @Override public boolean importData(TransferSupport support) {
                try {
                    if (support.isDataFlavorSupported(DataFlavor.imageFlavor)) {
                        Image img = (Image) support.getTransferable().getTransferData(DataFlavor.imageFlavor);
                        setImage(toBuffered(img));
                        return true;
                    }
                    if (support.isDataFlavorSupported(DataFlavor.javaFileListFlavor)) {
                        @SuppressWarnings("unchecked")
                        List<File> files = (List<File>) support.getTransferable().getTransferData(DataFlavor.javaFileListFlavor);
                        if (!files.isEmpty()) {
                            setImage(ImageIO.read(files.get(0)));
                            return true;
                        }
                    }
                    if (support.isDataFlavorSupported(DataFlavor.stringFlavor)) {
                        String s = (String) support.getTransferable().getTransferData(DataFlavor.stringFlavor);
                        try {
                            if (s.startsWith("http://") || s.startsWith("https://") || s.startsWith("file:")) {
                                setImage(ImageIO.read(new URL(s)));
                            } else {
                                setImage(ImageIO.read(new File(s.trim())));
                            }
                            return true;
                        } catch (Exception ignore) {}
                    }
                } catch (Exception ex) {
                    showError(ex);
                }
                return false;
            }
        });
    }

    private void pasteFromClipboard() {
        try {
            Clipboard cb = Toolkit.getDefaultToolkit().getSystemClipboard();
            Transferable t = cb.getContents(null);

            if (t != null && t.isDataFlavorSupported(DataFlavor.imageFlavor)) {
                Image img = (Image) t.getTransferData(DataFlavor.imageFlavor);
                setImage(toBuffered(img));
                return;
            }
            if (t != null && t.isDataFlavorSupported(DataFlavor.javaFileListFlavor)) {
                @SuppressWarnings("unchecked")
                List<File> files = (List<File>) t.getTransferData(DataFlavor.javaFileListFlavor);
                if (!files.isEmpty()) {
                    setImage(ImageIO.read(files.get(0)));
                    return;
                }
            }
            if (t != null && t.isDataFlavorSupported(DataFlavor.stringFlavor)) {
                String s = (String) t.getTransferData(DataFlavor.stringFlavor);
                try {
                    if (s.startsWith("http://") || s.startsWith("https://") || s.startsWith("file:")) {
                        setImage(ImageIO.read(new URL(s)));
                    } else {
                        File f = new File(s.trim());
                        if (f.exists()) setImage(ImageIO.read(f));
                        else JOptionPane.showMessageDialog(this, "클립보드 문자 데이터는 이미지가 아닙니다.");
                    }
                } catch (Exception ex) {
                    JOptionPane.showMessageDialog(this, "이미지로 해석할 수 없는 문자열입니다.");
                }
                return;
            }
            JOptionPane.showMessageDialog(this, "클립보드에 이미지가 없습니다.\n캡쳐 후 Ctrl+V로 붙여넣기 하세요.");
        } catch (Exception ex) {
            showError(ex);
        }
    }

    private void setImage(BufferedImage img) {
        if (img == null) return;
        this.original = img;
        updatePreviewScaled();
        infoLabel.setText("원본: " + img.getWidth() + " x " + img.getHeight() +
                (fitToWindow ? "  |  미리보기: 창 크기에 맞춤" : "  |  미리보기: 100%"));
    }

    private void updatePreviewScaled() {
        if (original == null) {
            previewLabel.setIcon(null);
            previewLabel.setText("클립보드에서 이미지 붙여넣기(Ctrl+V)");
            return;
        }
        if (!fitToWindow) {
            previewLabel.setIcon(new ImageIcon(original));
            previewLabel.setText("");
            return;
        }
        Dimension vp = scroll.getViewport().getExtentSize();
        if (vp.width <= 0 || vp.height <= 0) {
            previewLabel.setIcon(new ImageIcon(original));
            return;
        }
        // 비율 맞춰 스케일
        double sx = vp.width  / (double) original.getWidth();
        double sy = vp.height / (double) original.getHeight();
        double scale = Math.min(sx, sy);
        int w = Math.max(1, (int) Math.round(original.getWidth()  * scale));
        int h = Math.max(1, (int) Math.round(original.getHeight() * scale));

        Image scaled = original.getScaledInstance(w, h, Image.SCALE_SMOOTH);
        // 품질 좋은 스케일 버퍼
        BufferedImage scaledBuf = new BufferedImage(w, h, BufferedImage.TYPE_INT_ARGB);
        Graphics2D g2 = scaledBuf.createGraphics();
        g2.setRenderingHint(RenderingHints.KEY_INTERPOLATION, RenderingHints.VALUE_INTERPOLATION_BILINEAR);
        g2.setRenderingHint(RenderingHints.KEY_RENDERING, RenderingHints.VALUE_RENDER_QUALITY);
        g2.setRenderingHint(RenderingHints.KEY_ANTIALIASING, RenderingHints.VALUE_ANTIALIAS_ON);
        g2.drawImage(scaled, 0, 0, null);
        g2.dispose();

        previewLabel.setIcon(new ImageIcon(scaledBuf));
        previewLabel.setText("");
    }

    private void clearImage() {
        original = null;
        previewLabel.setIcon(null);
        previewLabel.setText("클립보드에서 이미지 붙여넣기(Ctrl+V)");
        infoLabel.setText("클립보드에서 이미지를 붙여넣기 하세요.");
    }

    private static BufferedImage toBuffered(Image img) {
        if (img instanceof BufferedImage bi) return bi;
        BufferedImage b = new BufferedImage(img.getWidth(null), img.getHeight(null), BufferedImage.TYPE_INT_ARGB);
        Graphics2D g = b.createGraphics();
        g.drawImage(img, 0, 0, null);
        g.dispose();
        return b;
    }

    private void showError(Exception ex) {
        ex.printStackTrace();
        JOptionPane.showMessageDialog(this, ex.getMessage(), "오류", JOptionPane.ERROR_MESSAGE);
    }


}
