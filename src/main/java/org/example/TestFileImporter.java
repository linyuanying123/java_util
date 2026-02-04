package org.example;

import java.io.IOException;
import java.sql.*;
import com.opencsv.exceptions.CsvValidationException;

public class TestFileImporter {
    public static void main(String[] args) {
        try {
            // 初始化数据库
            FileDataImporter.createDatabase();
            
            // 测试Excel导入
            System.out.println("测试Excel导入:");
            FileDataImporter.importExcel("test.xlsx", "excel_table");
            
            // 测试CSV导入
            System.out.println("\n测试CSV导入:");
            FileDataImporter.importCsv("test.csv", "csv_table");
            
            // 获取并显示内存表数据
            System.out.println("\nExcel内存表数据:");
            System.out.println(FileDataImporter.getTableData("excel_table"));
            
            System.out.println("\nCSV内存表数据:");
            System.out.println(FileDataImporter.getTableData("csv_table"));
            
            // 验证数据库数据
            verifyDatabaseData("excel_table");
            verifyDatabaseData("csv_table");
            
        } catch (IOException | CsvValidationException | SQLException e) {
            e.printStackTrace();
        }
    }
    
    private static void verifyDatabaseData(String tableName) throws SQLException {
        System.out.println("\n验证数据库表: " + tableName);
        try (Connection conn = FileDataImporter.getConnection();
             Statement stmt = conn.createStatement();
             ResultSet rs = stmt.executeQuery("SELECT * FROM " + tableName)) {
            
            ResultSetMetaData metaData = rs.getMetaData();
            int columnCount = metaData.getColumnCount();
            
            // 打印表头
            for (int i = 1; i <= columnCount; i++) {
                System.out.print(metaData.getColumnName(i) + "\t");
            }
            System.out.println();
            
            // 打印数据
            while (rs.next()) {
                for (int i = 1; i <= columnCount; i++) {
                    System.out.print(rs.getString(i) + "\t");
                }
                System.out.println();
            }
        }
    }
}
