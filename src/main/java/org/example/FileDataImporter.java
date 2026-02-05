package org.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import com.opencsv.CSVReader;
import com.opencsv.exceptions.CsvValidationException;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileReader;
import java.io.IOException;
import java.sql.*;
import java.util.*;
import java.util.Arrays;

/**
 * Excel和CSV文件数据导入工具类
 */
public class FileDataImporter {
    
    /**
     * 导入Excel文件数据
     * @param filePath 文件路径
     * @param tableName 目标表名
     * @throws IOException 文件读取异常
     */
    public static void importExcel(String filePath, String tableName) throws IOException {
        try (FileInputStream fis = new FileInputStream(filePath);
             Workbook workbook = new XSSFWorkbook(fis)) {
            
            Sheet sheet = workbook.getSheetAt(0);
            Row headerRow = sheet.getRow(0);
            
            // 获取表头
            List<String> headers = new ArrayList<>();
            for (Cell cell : headerRow) {
                headers.add(cell.getStringCellValue());
            }
            
            // TODO: 实现表创建逻辑
            createTableIfNotExists(tableName, headers);
            
            // 读取数据行
            for (int i = 1; i <= sheet.getLastRowNum(); i++) {
                Row row = sheet.getRow(i);
                List<Object> rowData = new ArrayList<>();
                for (Cell cell : row) {
                    switch (cell.getCellType()) {
                        case STRING:
                            rowData.add(cell.getStringCellValue());
                            break;
                        case NUMERIC:
                            rowData.add(cell.getNumericCellValue());
                            break;
                        case BOOLEAN:
                            rowData.add(cell.getBooleanCellValue());
                            break;
                        default:
                            rowData.add(null);
                    }
                }
                // TODO: 实现数据插入逻辑
                insertData(tableName, headers, rowData);
            }
        }
    }
    
    /**
     * 导入CSV文件数据
     * @param filePath 文件路径
     * @param tableName 目标表名
     * @throws IOException 文件读取异常
     */
    public static void importCsv(String filePath, String tableName) throws IOException, CsvValidationException {
        try (CSVReader reader = new CSVReader(new FileReader(filePath))) {
            // 读取表头
            String[] headers = reader.readNext();
            
            // TODO: 实现表创建逻辑
            createTableIfNotExists(tableName, Arrays.asList(headers));
            
            // 读取数据行
            String[] nextLine;
            while ((nextLine = reader.readNext()) != null) {
                // TODO: 实现数据插入逻辑
                insertData(tableName, Arrays.asList(headers), Arrays.asList((Object[])nextLine));
            }
        }
    }
    
    // 数据库配置(请根据实际MySQL配置修改)
    private static String dbUrl = "jdbc:mysql://localhost:3306/";
    private static String dbUser = "";
    private static String dbPassword = "";
    private static String dbName = "data_import_db";

    /**
     * 设置数据库连接配置
     * @param url 数据库URL
     * @param user 用户名
     * @param password 密码
     * @param name 数据库名
     */
    public static void setDbConfig(String url, String user, String password, String name) {
        dbUrl = url;
        dbUser = user;
        dbPassword = password;
        dbName = name;
    }
    
    // 内存存储结构
    private static final Map<String, List<List<Object>>> tables = new HashMap<>();
    private static final Map<String, List<String>> tableSchemas = new HashMap<>();
    
    // 初始化数据库连接
    public static Connection getConnection() throws SQLException {
        return DriverManager.getConnection(dbUrl + dbName, dbUser, dbPassword);
    }
    
    // 创建数据库
    public static void createDatabase() {
        try (Connection conn = DriverManager.getConnection(dbUrl, dbUser, dbPassword);
             Statement stmt = conn.createStatement()) {
            stmt.execute("CREATE DATABASE IF NOT EXISTS " + dbName);
        } catch (SQLException e) {
            e.printStackTrace();
        }
    }

    private static void createTableIfNotExists(String tableName, List<String> columns) {
        // 内存表
        if (!tables.containsKey(tableName)) {
            tables.put(tableName, new ArrayList<>());
            tableSchemas.put(tableName, new ArrayList<>(columns));
            System.out.println("创建内存表成功: " + tableName + " 结构: " + columns);
        }
        
        // 数据库表
        try (Connection conn = getConnection();
             Statement stmt = conn.createStatement()) {
            
            StringBuilder sql = new StringBuilder("CREATE TABLE IF NOT EXISTS ")
                .append(tableName).append(" (id INT AUTO_INCREMENT PRIMARY KEY, ");
            
            for (String column : columns) {
                sql.append(column).append(" VARCHAR(255), ");
            }
            
            sql.setLength(sql.length() - 2); // 移除最后的逗号和空格
            sql.append(")");
            
            stmt.execute(sql.toString());
            System.out.println("创建数据库表成功: " + tableName);
            
        } catch (SQLException e) {
            e.printStackTrace();
        }
    }
    
    private static void insertData(String tableName, List<String> columns, List<Object> values) {
        if (!tables.containsKey(tableName)) {
            throw new RuntimeException("表不存在: " + tableName);
        }
        
        // 验证数据与表结构匹配
        if (values.size() != tableSchemas.get(tableName).size()) {
            throw new RuntimeException("数据列数与表结构不匹配");
        }
        
        // 内存表
        tables.get(tableName).add(new ArrayList<>(values));
        System.out.println("成功添加数据到内存表: " + tableName);
        
        // 数据库表
        try (Connection conn = getConnection()) {
            StringBuilder sql = new StringBuilder("INSERT INTO ")
                .append(tableName).append(" (")
                .append(String.join(", ", columns))
                .append(") VALUES (");
            
            for (int i = 0; i < values.size(); i++) {
                sql.append("?, ");
            }
            
            sql.setLength(sql.length() - 2); // 移除最后的逗号和空格
            sql.append(")");
            
            try (PreparedStatement pstmt = conn.prepareStatement(sql.toString())) {
                for (int i = 0; i < values.size(); i++) {
                    pstmt.setString(i + 1, values.get(i).toString());
                }
                pstmt.executeUpdate();
                System.out.println("成功添加数据到数据库表: " + tableName);
            }
        } catch (SQLException e) {
            e.printStackTrace();
        }
    }
    
    /**
     * 获取表数据
     * @param tableName 表名
     * @return 表数据
     */
    public static List<List<Object>> getTableData(String tableName) {
        return new ArrayList<>(tables.getOrDefault(tableName, Collections.emptyList()));
    }
    
    /**
     * 获取表结构
     * @param tableName 表名
     * @return 表结构
     */
    public static List<String> getTableSchema(String tableName) {
        return new ArrayList<>(tableSchemas.getOrDefault(tableName, Collections.emptyList()));
    }
}
