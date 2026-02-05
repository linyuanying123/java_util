package org.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import javax.swing.*;
import java.awt.*;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;

public class ExcelStrikeThroughRemover {
    private JFrame mainFrame;
    private JFileChooser fileChooser;
    private JList<String> sheetList;
    private DefaultListModel<String> sheetListModel;
    private JButton processButton;
    private JTextArea logArea;
    private File currentFile;

    public ExcelStrikeThroughRemover() {
        initializeUI();
    }

    private void initializeUI() {
        mainFrame = new JFrame("Excel删除线记录移除工具");
        mainFrame.setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
        mainFrame.setSize(500, 500);
        mainFrame.setLayout(new BorderLayout(10, 10));

        // 文件选择面板
        JPanel filePanel = new JPanel(new FlowLayout(FlowLayout.LEFT));
        JButton selectFileButton = new JButton("选择Excel文件");
        fileChooser = new JFileChooser();
        selectFileButton.addActionListener(e -> selectExcelFile());
        filePanel.add(selectFileButton);
        mainFrame.add(filePanel, BorderLayout.NORTH);

        // Sheet选择面板
        JPanel sheetPanel = new JPanel(new BorderLayout());
        sheetPanel.setBorder(BorderFactory.createTitledBorder("选择要处理的Sheet(可多选)"));
        sheetListModel = new DefaultListModel<>();
        sheetList = new JList<>(sheetListModel);
        sheetList.setSelectionMode(ListSelectionModel.MULTIPLE_INTERVAL_SELECTION);
        sheetList.setVisibleRowCount(5);
        sheetPanel.add(new JScrollPane(sheetList), BorderLayout.CENTER);
        mainFrame.add(sheetPanel, BorderLayout.CENTER);

        // 处理按钮
        processButton = new JButton("开始处理");
        processButton.setEnabled(false);
        processButton.addActionListener(e -> processExcelFile());
        mainFrame.add(processButton, BorderLayout.SOUTH);

        // 日志区域
        logArea = new JTextArea();
        logArea.setEditable(false);
        mainFrame.add(new JScrollPane(logArea), BorderLayout.EAST);
    }

    private void selectExcelFile() {
        int returnVal = fileChooser.showOpenDialog(mainFrame);
        if (returnVal == JFileChooser.APPROVE_OPTION) {
            currentFile = fileChooser.getSelectedFile();
            logArea.append("已选择文件: " + currentFile.getName() + "\n");
            
            try (FileInputStream fis = new FileInputStream(currentFile)) {
                Workbook workbook = new XSSFWorkbook(fis);
                
                // 填充Sheet列表
                sheetListModel.clear();
                for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
                    sheetListModel.addElement(workbook.getSheetName(i));
                }
                processButton.setEnabled(true);
                
            } catch (IOException e) {
                logArea.append("读取文件错误: " + e.getMessage() + "\n");
            }
        }
    }
    }

    private void processExcelFile() {
        if (currentFile == null || sheetList.getSelectedValuesList().isEmpty()) {
            JOptionPane.showMessageDialog(mainFrame, "请先选择文件和Sheet", "错误", JOptionPane.ERROR_MESSAGE);
            return;
        }

        try (FileInputStream fis = new FileInputStream(currentFile);
             Workbook workbook = new XSSFWorkbook(fis)) {
            
            List<String> selectedSheets = sheetList.getSelectedValuesList();
            int totalRemoved = 0;
            
            for (String sheetName : selectedSheets) {
                Sheet sheet = workbook.getSheet(sheetName);
                if (sheet == null) continue;
                
                List<Integer> rowsToRemove = new ArrayList<>();
                
                // 检查前三列中的删除线
                for (Row row : sheet) {
                    for (int i = 0; i < 3 && i < row.getLastCellNum(); i++) {
                        Cell cell = row.getCell(i);
                        if (cell != null) {
                            CellStyle style = cell.getCellStyle();
                            Font font = workbook.getFontAt(style.getFontIndex());
                            
                            if (font.getStrikeout()) {
                                rowsToRemove.add(row.getRowNum());
                                break;
                            }
                        }
                    }
}
                
                // 删除行(从后往前删除避免索引问题)
                for (int i = rowsToRemove.size() - 1; i >= 0; i--) {
                    Row row = sheet.getRow(rowsToRemove.get(i));
                    if (row != null) {
                        sheet.removeRow(row);
                    }
                }
                
                totalRemoved += rowsToRemove.size();
                logArea.append("Sheet [" + sheetName + "] 已删除 " + rowsToRemove.size() + " 行记录\n");
            }
            
            // 保存文件
            String outputPath = currentFile.getAbsolutePath().replace(".xlsx", "_processed.xlsx");
            try (FileOutputStream fos = new FileOutputStream(outputPath)) {
                workbook.write(fos);
                logArea.append("\n处理完成! 共删除 " + totalRemoved + " 行记录\n");
                logArea.append("结果已保存到: " + outputPath + "\n");
                
                // 完成后提示用户
                JOptionPane.showMessageDialog(mainFrame, 
                    "处理完成!\n共删除 " + totalRemoved + " 行记录\n结果已保存到: " + outputPath,
                    "处理完成", 
                    JOptionPane.INFORMATION_MESSAGE);
            }
            
        } catch (IOException e) {
            logArea.append("处理文件错误: " + e.getMessage() + "\n");
            JOptionPane.showMessageDialog(mainFrame, "处理文件错误: " + e.getMessage(), "错误", JOptionPane.ERROR_MESSAGE);
        }
    }

    public void show() {
        mainFrame.setVisible(true);
    }

    public static void main(String[] args) {
        SwingUtilities.invokeLater(() -> {
            ExcelStrikeThroughRemover remover = new ExcelStrikeThroughRemover();
            remover.show();
        });
    }
}
}
