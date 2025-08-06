package com.jpa;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;

//TIP To <b>Run</b> code, press <shortcut actionId="Run"/> or
// click the <icon src="AllIcons.Actions.Execute"/> icon in the gutter.
public class Main {
    public static void main(String[] args) {
        String inputFile = "ss.xlsx";
        String outputFile = "ss_updated.xlsx";
        String newValue1 = "Location: AMEX Knitting and dyeing industry LTD (3rd replacement)";
        String newValue2 = "S.S. Engineers & Construction, 154, Motijheel C/A, Dhaka-1000.";

        try (FileInputStream fis = new FileInputStream(inputFile);
             Workbook workbook = new XSSFWorkbook(fis)) {

            int cont = 0;
            for (Sheet sheet : workbook) {
                Row row = sheet.getRow(2); // A3 = row 2 (0-based index)
                if (row == null) {
                    row = sheet.createRow(2);
                }

                Cell cell = row.getCell(0); // Column A = index 0
                if (cell == null) {
                    cell = row.createCell(0);
                }

                cell.setCellValue(newValue1);

                row = sheet.getRow(0); // A3 = row 2 (0-based index)
                if (row == null) {
                    row = sheet.createRow(0);
                }

                cell = row.getCell(0); // Column A = index 0
                if (cell == null) {
                    cell = row.createCell(0);
                }

                cell.setCellValue(newValue2);
                cont++;
                System.out.println(sheet.getSheetName());
                try {
                    Thread.sleep(1000);
                } catch (InterruptedException e) {
                    throw new RuntimeException(e);
                }
            }

            try (FileOutputStream fos = new FileOutputStream(outputFile)) {
                workbook.write(fos);
                System.out.println("Full Sheet updated: "+cont);
            }

        } catch (IOException e) {
            e.printStackTrace();
        }
    }
}