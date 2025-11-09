import java.sql.*;
import java.util.Scanner;
import java.lang.Math;

public class Main {
    public static void main(String[] args) throws Exception {
        Scanner sc = new Scanner(System.in);

        // Подключаемся к БД
        String url = "jdbc:mysql://localhost:3306/dz1_math";
        String user = "root";
        String pass = "0000";
        Connection conn = DriverManager.getConnection(url, user, pass);
        Statement st = conn.createStatement();

        // СОздаем таблицу с результатами
        st.execute("CREATE TABLE IF NOT EXISTS results (" +
                "id INT AUTO_INCREMENT PRIMARY KEY, " +
                "operation VARCHAR(20), " +
                "a DOUBLE, " +
                "b DOUBLE, " +
                "result DOUBLE)");

        // Цикл основной программы
        while (true) {
            System.out.println("\nМеню:");
            System.out.println("1. Показать таблицы MySQL");
            System.out.println("2. Создать таблицу в MySQL");
            System.out.println("3. Сложение");
            System.out.println("4. Вычитание");
            System.out.println("5. Умножение");
            System.out.println("6. Деление");
            System.out.println("7. Остаток от деления");
            System.out.println("8. Модуль числа");
            System.out.println("9. Возведение в степень");
            System.out.println("10. Сохранить все данные");
            System.out.println("0. Выход");

            System.out.print("Выберите пункт: ");
            int choice = sc.nextInt();

            // выйти из программы
            if (choice == 0) break;

            // Вывести все таблицы из MySQL
            if (choice == 1) {
                ResultSet rs = st.executeQuery("SHOW TABLES");
                while (rs.next()) {
                    System.out.println(rs.getString(1));
                }
            }

            // Создать таблицу в MySQL
            else if (choice == 2) {
                st.execute("CREATE TABLE IF NOT EXISTS results (" +
                        "id INT AUTO_INCREMENT PRIMARY KEY, " +
                        "operation VARCHAR(20), " +
                        "a DOUBLE, " +
                        "b DOUBLE, " +
                        "result DOUBLE)");
                System.out.println("Таблица results создана или уже существует.");
            }

            // Математические операции
            else if (choice >= 3 && choice <= 9) {
                System.out.print("Введите первое число: ");
                double a = sc.nextDouble();
                double b = 0;
                double res = 0;

                if (choice != 8) {
                    System.out.print("Введите второе число: ");
                    b = sc.nextDouble();
                }

                // Обработка деления на ноль
                if ((choice == 6 || choice == 7) && b == 0) {
                    System.out.println("Ошибка: деление на ноль невозможно!");
                    continue;
                }

                if (choice == 3) {
                    res = a + b;
                    st.execute("INSERT INTO results (operation,a,b,result) VALUES ('+'," + a + "," + b + "," + res + ")");
                }
                if (choice == 4) {
                    res = a - b;
                    st.execute("INSERT INTO results (operation,a,b,result) VALUES ('-'," + a + "," + b + "," + res + ")");
                }
                if (choice == 5) {
                    res = a * b;
                    st.execute("INSERT INTO results (operation,a,b,result) VALUES ('*'," + a + "," + b + "," + res + ")");
                }
                if (choice == 6) {
                    res = a / b;
                    st.execute("INSERT INTO results (operation,a,b,result) VALUES ('/'," + a + "," + b + "," + res + ")");
                }
                if (choice == 7) {
                    res = a % b;
                    st.execute("INSERT INTO results (operation,a,b,result) VALUES ('%'," + a + "," + b + "," + res + ")");
                }
                if (choice == 8) {
                    res = Math.abs(a);
                    st.execute("INSERT INTO results (operation,a,result) VALUES ('abs'," + a + "," + res + ")");
                }
                if (choice == 9) {
                    res = Math.pow(a, b);
                    st.execute("INSERT INTO results (operation,a,b,result) VALUES ('pow'," + a + "," + b + "," + res + ")");
                }

                System.out.println("Результат = " + res);
            } else if (choice == 10) {
                ResultSet rs = st.executeQuery("SELECT * FROM results");
                while (rs.next()) {
                    System.out.println(rs.getInt("id") + " | " +
                            rs.getString("operation") + " | " +
                            rs.getDouble("a") + " | " +
                            rs.getDouble("b") + " | " +
                            rs.getDouble("result"));
                }

                // Выгрузка в excel
                org.apache.poi.xssf.usermodel.XSSFWorkbook workbook = new org.apache.poi.xssf.usermodel.XSSFWorkbook();
                org.apache.poi.ss.usermodel.Sheet sheet = workbook.createSheet("Results");

                org.apache.poi.ss.usermodel.Row header = sheet.createRow(0);
                header.createCell(0).setCellValue("ID");
                header.createCell(1).setCellValue("Operation");
                header.createCell(2).setCellValue("A");
                header.createCell(3).setCellValue("B");
                header.createCell(4).setCellValue("Result");

                rs = st.executeQuery("SELECT * FROM results");
                int rowNum = 1;
                while (rs.next()) {
                    org.apache.poi.ss.usermodel.Row row = sheet.createRow(rowNum++);
                    row.createCell(0).setCellValue(rs.getInt("id"));
                    row.createCell(1).setCellValue(rs.getString("operation"));
                    row.createCell(2).setCellValue(rs.getDouble("a"));
                    row.createCell(3).setCellValue(rs.getDouble("b"));
                    row.createCell(4).setCellValue(rs.getDouble("result"));
                }

                String fileName = "results.xlsx";
                java.io.FileOutputStream out = new java.io.FileOutputStream(fileName);
                workbook.write(out);
                out.close();
                workbook.close();

                System.out.println("Данные сохранены в файл " + fileName);
            }
        }

        System.out.println("Работа завершена.");
        conn.close();
    }
}
