package org.example;

import org.apache.poi.ss.usermodel.*;

import java.io.File;
import java.io.FileInputStream;
import java.nio.file.*;
import java.util.HashSet;
import java.util.Set;

public class Main {

    public static void main(String[] args) {

        try {
            // ===== CONFIG =====
            String excelPath = "C:\\COPY_PO\\DATA\\po_list.xlsx";
            String sourceDir = "C:\\COPY_PO\\PDF_SOURCE";
            String matchDir = "C:\\COPY_PO\\PDF_TARGET";
            String notMatchDir = "C:\\COPY_PO\\ERROR";

            Set<String> poSet = new HashSet<>();
            Set<String> foundSet = new HashSet<>();

            // ===== LOAD EXCEL =====
            FileInputStream fis = new FileInputStream(excelPath);
            Workbook workbook = WorkbookFactory.create(fis);
            Sheet sheet = workbook.getSheetAt(0);

            for (Row row : sheet) {
                Cell cell = row.getCell(0);
                if (cell != null) {
                    cell.setCellType(CellType.STRING);
                    String po = cell.getStringCellValue().trim().toUpperCase();

                    if (!po.isEmpty()) {
                        poSet.add(po);
                    }
                }
            }

            workbook.close();
            fis.close();

            System.out.println("Total PO di Excel: " + poSet.size());

            // ===== VALIDASI SOURCE =====
            File sourceFolder = new File(sourceDir);

            if (!sourceFolder.exists()) {
                System.out.println("❌ Folder SOURCE tidak ditemukan!");
                return;
            }

            File[] files = sourceFolder.listFiles();

            if (files == null || files.length == 0) {
                System.out.println("❌ Folder SOURCE kosong!");
            } else {
                System.out.println("Jumlah file di SOURCE: " + files.length);
            }

            new File(matchDir).mkdirs();
            new File(notMatchDir).mkdirs();

            int matchCount = 0;
            int notMatchCount = 0;

            // ===== PROSES FILE =====
            if (files != null) {
                for (File file : files) {

                    if (file.isFile() && file.getName().toLowerCase().endsWith(".txt")) {

                        String fileName = file.getName();

                        // ambil nama file tanpa extension
                        String poNumber = fileName
                                .replace(".txt", "")
                                .replace(".TXT", "")
                                .trim()
                                .toUpperCase();

                        Path sourcePath = file.toPath();

                        if (poSet.contains(poNumber)) {

                            Path targetPath = Paths.get(matchDir, fileName);
                            Files.move(sourcePath, targetPath, StandardCopyOption.REPLACE_EXISTING);

                            System.out.println("✅ MATCH  : " + fileName);

                            matchCount++;
                            foundSet.add(poNumber);

                        } else {

                            Path targetPath = Paths.get(notMatchDir, fileName);
                            Files.move(sourcePath, targetPath, StandardCopyOption.REPLACE_EXISTING);

                            System.out.println("❌ NOT MATCH: " + fileName);

                            notMatchCount++;
                        }
                    }
                }
            }

            // ===== PO NOT FOUND =====
            System.out.println("\n===== PO NOT FOUND =====");

            int notFoundCount = 0;

            for (String po : poSet) {
                if (!foundSet.contains(po)) {
                    System.out.println("⚠️ PO NOT FOUND: " + po);
                    notFoundCount++;
                }
            }

            // ===== SUMMARY =====
            System.out.println("\n===== HASIL =====");
            System.out.println("MATCH       : " + matchCount);
            System.out.println("NOT MATCH   : " + notMatchCount);
            System.out.println("PO NOT FOUND: " + notFoundCount);
            System.out.println("SELESAI ✅");

        } catch (Exception e) {
            e.printStackTrace();
        }
    }
}