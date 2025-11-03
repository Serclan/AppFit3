package com.mycompany.app_fit;

import java.awt.Color;
import java.io.*;
import java.util.Date;
import javax.swing.*;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.*;
import org.apache.pdfbox.pdmodel.*;
import org.apache.pdfbox.pdmodel.graphics.image.PDImageXObject;
import org.apache.pdfbox.pdmodel.font.PDType1Font;
import org.apache.pdfbox.pdmodel.font.Standard14Fonts;
import org.jfree.chart.*;
import org.jfree.chart.plot.PlotOrientation;
import org.jfree.chart.ChartUtils;
import org.jfree.data.category.DefaultCategoryDataset;

public class IMC extends javax.swing.JFrame {

    private static final String EXCEL_FILE = "IMC.xlsx";
    private static final String LOGO = "logo.png";
    private static final String JPG_CHART = "Grafico_IMC.jpg";
    private static final String PDF = "Informe_IMC.pdf";

    public IMC() {
        initComponents();
        getContentPane().setBackground(new Color(245,246,245));
        setSize(850,500);
        setLocationRelativeTo(null);
    }

    private double calcularIMC(double peso, double altura) {
        return peso / (altura * altura);
    }

    private void guardarEnExcel(double peso, double altura, double imc) throws IOException {
        XSSFWorkbook wb;
        XSSFSheet sh;
        File f = new File(EXCEL_FILE);
        if (f.exists()) {
            wb = new XSSFWorkbook(new FileInputStream(f));
        } else {
            wb = new XSSFWorkbook();
            sh = wb.createSheet("IMC");
            Row h = sh.createRow(0);
            h.createCell(0).setCellValue("Peso (kg)");
            h.createCell(1).setCellValue("Altura (m)");
            h.createCell(2).setCellValue("IMC");
            h.createCell(3).setCellValue("Fecha");
            for (int i = 0; i < 4; i++) sh.autoSizeColumn(i);
        }
        sh = wb.getSheetAt(0);
        Row r = sh.createRow(sh.getLastRowNum() + 1);
        r.createCell(0).setCellValue(peso);
        r.createCell(1).setCellValue(altura);
        r.createCell(2).setCellValue(imc);
        r.createCell(3).setCellValue(new Date().toString());
        try (FileOutputStream fos = new FileOutputStream(EXCEL_FILE)) {
            wb.write(fos);
        }
        wb.close();
    }

    private void grafico(double imcActual) throws IOException {
        double promedio = calcularPromedioIMC();
        DefaultCategoryDataset dataset = new DefaultCategoryDataset();
        dataset.addValue(imcActual, "IMC", "Tú");
        dataset.addValue(promedio, "IMC", "Promedio");
        JFreeChart barChart = ChartFactory.createBarChart(
            "Tu IMC vs Promedio",
            "Categoría",
            "IMC",
            dataset,
            PlotOrientation.VERTICAL,
            true, true, false
        );
        ChartUtils.saveChartAsJPEG(new File(JPG_CHART), barChart, 600, 400);
    }

    private double calcularPromedioIMC() throws IOException {
        File f = new File(EXCEL_FILE);
        if (!f.exists()) return 0;
        try (FileInputStream fis = new FileInputStream(f);
             XSSFWorkbook wb = new XSSFWorkbook(fis)) {
            Sheet sh = wb.getSheetAt(0);
            int filas = sh.getLastRowNum();
            if (filas < 1) return 0;
            double suma = 0;
            for (int i = 1; i <= filas; i++) {
                Row r = sh.getRow(i);
                if (r != null && r.getCell(2) != null)
                    suma += r.getCell(2).getNumericCellValue();
            }
            return Math.round(suma / filas * 100.0) / 100.0;
        }
    }

    private void insertarGraficoEnExcel() throws IOException {
        if (!new File(JPG_CHART).exists()) return;
        XSSFWorkbook wb = new XSSFWorkbook(new FileInputStream(EXCEL_FILE));
        XSSFSheet sh = wb.getSheetAt(0);
        XSSFDrawing drawing = sh.createDrawingPatriarch();
        drawing.getShapes().removeIf(shape -> shape instanceof XSSFPicture);
        byte[] bytes = new FileInputStream(JPG_CHART).readAllBytes();
        int picIdx = wb.addPicture(bytes, Workbook.PICTURE_TYPE_JPEG);
        XSSFClientAnchor anchor = new XSSFClientAnchor(0, 0, 0, 0, 5, 2, 11, 16);
        XSSFPicture pic = drawing.createPicture(anchor, picIdx);
        pic.resize();
        try (FileOutputStream fos = new FileOutputStream(EXCEL_FILE)) {
            wb.write(fos);
        }
        wb.close();
    }

    private void generarPDF() throws IOException {
        PDDocument doc = new PDDocument();
        PDPage page = new PDPage();
        doc.addPage(page);
        PDPageContentStream cs = new PDPageContentStream(doc, page);
        cs.beginText();
        cs.setFont(new PDType1Font(Standard14Fonts.FontName.HELVETICA_BOLD), 18);
        cs.newLineAtOffset(50, 750);
        cs.showText("Informe IMC - Tu vs Promedio");
        cs.endText();
        if (new File(LOGO).exists()) {
            PDImageXObject logo = PDImageXObject.createFromFile(LOGO, doc);
            cs.drawImage(logo, 450, 720, 100, 80);
        }
        if (new File(JPG_CHART).exists()) {
            PDImageXObject chart = PDImageXObject.createFromFile(JPG_CHART, doc);
            cs.drawImage(chart, 50, 380, 500, 320);
        }
        cs.beginText();
        cs.setFont(new PDType1Font(Standard14Fonts.FontName.HELVETICA), 11);
        cs.newLineAtOffset(50, 350);
        cs.showText("Historial de registros:");
        cs.endText();
        float y = 330;
        try (FileInputStream fis = new FileInputStream(EXCEL_FILE);
             XSSFWorkbook wb = new XSSFWorkbook(fis)) {
            Sheet sh = wb.getSheetAt(0);
            for (int i = 1; i <= sh.getLastRowNum(); i++) {
                Row r = sh.getRow(i);
                if (r == null) continue;
                String linea = String.format("IMC: %.2f | %s",
                    r.getCell(2).getNumericCellValue(),
                    r.getCell(3).getStringCellValue().substring(0,10));
                cs.beginText();
                cs.newLineAtOffset(50, y);
                cs.showText(linea);
                cs.endText();
                y -= 18;
            }
        }
        cs.close();
        doc.save(PDF);
        doc.close();
    }
    
    /**
     * This method is called from within the constructor to initialize the form.
     * WARNING: Do NOT modify this code. The content of this method is always
     * regenerated by the Form Editor.
     */
    @SuppressWarnings("unchecked")
    // <editor-fold defaultstate="collapsed" desc="Generated Code">//GEN-BEGIN:initComponents
    private void initComponents() {
        java.awt.GridBagConstraints gridBagConstraints;

        jLabel1 = new javax.swing.JLabel();
        jLabel2 = new javax.swing.JLabel();
        jLabel3 = new javax.swing.JLabel();
        jTextField1 = new javax.swing.JTextField();
        jTextField2 = new javax.swing.JTextField();
        jLabel4 = new javax.swing.JLabel();
        jButton1 = new javax.swing.JButton();
        jLabel5 = new javax.swing.JLabel();
        jLabel6 = new javax.swing.JLabel();
        jButton2 = new javax.swing.JButton();
        jButton3 = new javax.swing.JButton();

        setDefaultCloseOperation(javax.swing.WindowConstants.EXIT_ON_CLOSE);
        getContentPane().setLayout(new java.awt.GridBagLayout());

        jLabel1.setFont(new java.awt.Font("Segoe UI Black", 2, 36)); // NOI18N
        jLabel1.setForeground(new java.awt.Color(38, 50, 56));
        jLabel1.setText("Calculador de IMC");
        gridBagConstraints = new java.awt.GridBagConstraints();
        gridBagConstraints.gridx = 1;
        gridBagConstraints.gridy = 0;
        gridBagConstraints.insets = new java.awt.Insets(20, 20, 20, 20);
        getContentPane().add(jLabel1, gridBagConstraints);

        jLabel2.setFont(new java.awt.Font("Segoe UI", 0, 24)); // NOI18N
        jLabel2.setForeground(new java.awt.Color(38, 50, 56));
        jLabel2.setText("Peso");
        gridBagConstraints = new java.awt.GridBagConstraints();
        gridBagConstraints.gridx = 0;
        gridBagConstraints.gridy = 2;
        gridBagConstraints.insets = new java.awt.Insets(20, 20, 20, 20);
        getContentPane().add(jLabel2, gridBagConstraints);

        jLabel3.setFont(new java.awt.Font("Segoe UI", 0, 24)); // NOI18N
        jLabel3.setForeground(new java.awt.Color(38, 50, 56));
        jLabel3.setText("Altura");
        gridBagConstraints = new java.awt.GridBagConstraints();
        gridBagConstraints.gridx = 0;
        gridBagConstraints.gridy = 1;
        gridBagConstraints.insets = new java.awt.Insets(20, 20, 20, 20);
        getContentPane().add(jLabel3, gridBagConstraints);

        jTextField1.setForeground(new java.awt.Color(38, 50, 56));
        jTextField1.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jTextField1ActionPerformed(evt);
            }
        });
        gridBagConstraints = new java.awt.GridBagConstraints();
        gridBagConstraints.gridx = 1;
        gridBagConstraints.gridy = 1;
        gridBagConstraints.fill = java.awt.GridBagConstraints.BOTH;
        gridBagConstraints.insets = new java.awt.Insets(20, 20, 20, 20);
        getContentPane().add(jTextField1, gridBagConstraints);

        jTextField2.setForeground(new java.awt.Color(38, 50, 56));
        jTextField2.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jTextField2ActionPerformed(evt);
            }
        });
        gridBagConstraints = new java.awt.GridBagConstraints();
        gridBagConstraints.gridx = 1;
        gridBagConstraints.gridy = 2;
        gridBagConstraints.fill = java.awt.GridBagConstraints.BOTH;
        gridBagConstraints.insets = new java.awt.Insets(20, 20, 20, 20);
        getContentPane().add(jTextField2, gridBagConstraints);

        jLabel4.setFont(new java.awt.Font("Segoe UI", 0, 18)); // NOI18N
        jLabel4.setForeground(new java.awt.Color(38, 50, 56));
        jLabel4.setText("Resultado");
        gridBagConstraints = new java.awt.GridBagConstraints();
        gridBagConstraints.gridx = 1;
        gridBagConstraints.gridy = 3;
        gridBagConstraints.anchor = java.awt.GridBagConstraints.WEST;
        getContentPane().add(jLabel4, gridBagConstraints);

        jButton1.setForeground(new java.awt.Color(38, 50, 56));
        jButton1.setText("Calcular");
        jButton1.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton1ActionPerformed(evt);
            }
        });
        gridBagConstraints = new java.awt.GridBagConstraints();
        gridBagConstraints.gridx = 1;
        gridBagConstraints.gridy = 3;
        getContentPane().add(jButton1, gridBagConstraints);

        jLabel5.setForeground(new java.awt.Color(38, 50, 56));
        jLabel5.setText("metros");
        gridBagConstraints = new java.awt.GridBagConstraints();
        gridBagConstraints.gridx = 2;
        gridBagConstraints.gridy = 1;
        getContentPane().add(jLabel5, gridBagConstraints);

        jLabel6.setForeground(new java.awt.Color(38, 50, 56));
        jLabel6.setText("Kgs");
        gridBagConstraints = new java.awt.GridBagConstraints();
        gridBagConstraints.gridx = 2;
        gridBagConstraints.gridy = 2;
        getContentPane().add(jLabel6, gridBagConstraints);

        jButton2.setForeground(new java.awt.Color(38, 50, 56));
        jButton2.setText("Inicio");
        jButton2.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton2ActionPerformed(evt);
            }
        });
        gridBagConstraints = new java.awt.GridBagConstraints();
        gridBagConstraints.gridx = 1;
        gridBagConstraints.gridy = 3;
        gridBagConstraints.anchor = java.awt.GridBagConstraints.EAST;
        getContentPane().add(jButton2, gridBagConstraints);

        jButton3.setForeground(new java.awt.Color(38, 50, 56));
        jButton3.setText("Guardar");
        jButton3.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                jButton3ActionPerformed(evt);
            }
        });
        gridBagConstraints = new java.awt.GridBagConstraints();
        gridBagConstraints.gridx = 1;
        gridBagConstraints.gridy = 4;
        gridBagConstraints.insets = new java.awt.Insets(20, 20, 20, 20);
        getContentPane().add(jButton3, gridBagConstraints);

        pack();
    }// </editor-fold>//GEN-END:initComponents

    private void jTextField1ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jTextField1ActionPerformed

     
    }//GEN-LAST:event_jTextField1ActionPerformed

    private void jTextField2ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jTextField2ActionPerformed

     
    }//GEN-LAST:event_jTextField2ActionPerformed

    private void jButton1ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton1ActionPerformed
try {
            double a = Double.parseDouble(jTextField1.getText().trim());
            double p = Double.parseDouble(jTextField2.getText().trim());
            if (a <= 0 || p <= 0) throw new Exception();
            double imc = Math.round(calcularIMC(p,a)*100.0)/100.0;
            jLabel4.setText("Resultado: " + imc);
        } catch (Exception ex) {
            JOptionPane.showMessageDialog(this,
                    "Ingrese valores positivos.", "Error", JOptionPane.ERROR_MESSAGE);
        }
    }//GEN-LAST:event_jButton1ActionPerformed

    private void jButton2ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton2ActionPerformed
        Inicio v = new Inicio();
        v.setVisible(true);
        v.setSize(600, 600);
        v.setLocationRelativeTo(null);
        this.dispose();
    }//GEN-LAST:event_jButton2ActionPerformed

    private void jButton3ActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_jButton3ActionPerformed
try {
            double altura = Double.parseDouble(jTextField1.getText().trim());
            double peso = Double.parseDouble(jTextField2.getText().trim());
            if (altura <= 0 || peso <= 0) throw new Exception("Valores no válidos");

            double imc = Math.round(calcularIMC(peso, altura) * 100.0) / 100.0;


            guardarEnExcel(peso, altura, imc);


            grafico(imc);


            insertarGraficoEnExcel();


            generarPDF();

            JOptionPane.showMessageDialog(this,
                "Realizado");

        } catch (Exception ex) {
            JOptionPane.showMessageDialog(this, ex.getMessage(), "Error", JOptionPane.ERROR_MESSAGE);
        }
    }//GEN-LAST:event_jButton3ActionPerformed

    public static void main(String args[]) {
        try {
            for (javax.swing.UIManager.LookAndFeelInfo info : javax.swing.UIManager.getInstalledLookAndFeels()) {
                if ("Nimbus".equals(info.getName())) {
                    javax.swing.UIManager.setLookAndFeel(info.getClassName());
                    break;
                }
            }
        } catch (Exception ex) {
            java.util.logging.Logger.getLogger(IMC.class.getName()).log(
                java.util.logging.Level.SEVERE, null, ex);
        }

        java.awt.EventQueue.invokeLater(() -> new IMC().setVisible(true));
    }

    // Variables declaration - do not modify//GEN-BEGIN:variables
    private javax.swing.JButton jButton1;
    private javax.swing.JButton jButton2;
    private javax.swing.JButton jButton3;
    private javax.swing.JLabel jLabel1;
    private javax.swing.JLabel jLabel2;
    private javax.swing.JLabel jLabel3;
    private javax.swing.JLabel jLabel4;
    private javax.swing.JLabel jLabel5;
    private javax.swing.JLabel jLabel6;
    private javax.swing.JTextField jTextField1;
    private javax.swing.JTextField jTextField2;
    // End of variables declaration//GEN-END:variables
}
