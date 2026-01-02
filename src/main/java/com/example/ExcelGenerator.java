package com.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.io.IOException;

public class ExcelGenerator {

    public static void main(String[] args) {
        String nomFichier = "mon_classeur_excel.xlsx";
        try {
            // 1. Créer le classeur Excel
            Workbook classeur = new XSSFWorkbook();
            Sheet feuille = classeur.createSheet("Feuille1");

            // 2. Ajouter un titre
            Row ligneTitre = feuille.createRow(0);
            Cell celluleTitre = ligneTitre.createCell(0);
            celluleTitre.setCellValue("Mon classeur Excel généré avec Apache POI");

            // Style pour le titre
            CellStyle styleTitre = classeur.createCellStyle();
            Font policeTitre = classeur.createFont();
            policeTitre.setBold(true);
            policeTitre.setFontHeightInPoints((short) 14);
            styleTitre.setFont(policeTitre);
            celluleTitre.setCellStyle(styleTitre);

            // 3. Ajouter des données d'exemple
            String[][] donnees = {
                {"Nom", "Âge", "Ville"},
                {"Alice", "25", "Paris"},
                {"Bob", "30", "Lyon"},
                {"Charlie", "35", "Marseille"}
            };

            for (int i = 0; i < donnees.length; i++) {
                Row ligne = feuille.createRow(i + 1);
                for (int j = 0; j < donnees[i].length; j++) {
                    Cell cellule = ligne.createCell(j);
                    cellule.setCellValue(donnees[i][j]);
                }
            }

            // Ajuster la largeur des colonnes
            for (int i = 0; i < donnees[0].length; i++) {
                feuille.autoSizeColumn(i);
            }

            // 4. Sauvegarder le fichier
            try (FileOutputStream sortie = new FileOutputStream(nomFichier)) {
                classeur.write(sortie);
            }
            classeur.close();

            System.out.println("✅ Classeur Excel créé avec succès : " + nomFichier);

        } catch (IOException e) {
            System.err.println("❌ Erreur lors de la création du classeur Excel : " + e.getMessage());
            e.printStackTrace();
        }
    }
}