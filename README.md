# JavaExcel - Générateur de feuilles de calcul Excel avec Apache POI

Ce projet génère des feuilles de calcul Excel (.xlsx) en utilisant la bibliothèque Apache POI. Il crée un classeur avec une feuille contenant un titre et des données d'exemple.

## Installation de Java et Maven

### Sous macOS

1. Installez [Homebrew](https://brew.sh/) si ce n'est pas déjà fait :
   ```sh
   /bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
   ```
2. Installez Java 21 ou mieux :
   ```sh
   brew install openjdk@21
   ```
   Ajoutez Java à votre PATH (si nécessaire) :
   ```sh
   echo 'export PATH="/opt/homebrew/opt/openjdk@21/bin:$PATH"' >> ~/.zshrc
   source ~/.zshrc
   ```
3. Installez Maven :
   ```sh
   brew install maven
   ```

### Sous Windows

1. Téléchargez Java 21 (ou mieux) depuis [Adoptium.net](https://adoptium.net/fr/temurin/releases/).
   - Choisissez l'installateur MSI pour Windows, puis suivez les instructions pour installer Java.
   - Lors de l'installation, cochez l'option pour ajouter Java au PATH si disponible.
2. Installez Maven :
   - Téléchargez la dernière version binaire de Maven depuis [https://maven.apache.org/download.cgi](https://maven.apache.org/download.cgi).
   - Décompressez l'archive ZIP dans un dossier (ex : `C:\maven`).
   - Ajoutez le chemin du dossier `bin` de Maven à la variable d'environnement `PATH` :
     1. Ouvrez le menu Démarrer, recherchez « variables d'environnement » et ouvrez « Modifier les variables d'environnement système ».
     2. Cliquez sur « Variables d'environnement… ».
     3. Dans la section « Variables système », sélectionnez la variable `Path` puis cliquez sur « Modifier… ».
     4. Cliquez sur « Nouveau » et ajoutez le chemin complet du dossier `bin` de Maven (ex : `C:\maven\bin`).
     5. Cliquez sur OK pour valider et fermez toutes les fenêtres.
3. Redémarrez le terminal pour que les variables d'environnement soient prises en compte.

### Vérification

Vérifiez l'installation avec :
```sh
java -version
mvn -version
```
Les deux commandes doivent afficher la version installée.

## Récupération du projet

Clonez le dépôt GitHub ou téléchargez le fichier ZIP :
- Clone : `git clone https://github.com/dlemire/javaexcel.git`
- ZIP : [Télécharger le ZIP](https://github.com/dlemire/javaexcel/archive/refs/heads/main.zip)

Placez les fichiers dans un dossier approprié sur votre machine.

## Compilation

Dans le dossier du projet, exécutez :

```bash
mvn clean package
```

Cette commande produit le JAR dans `target/` (un JAR qui contient les dépendances).

## Exécution

- En développement, vous pouvez lancer via Maven :
  ```sh
  mvn exec:java
  ```
- Exécuter le JAR construit :
  ```sh
  java -jar target/javaexcel-1.0-SNAPSHOT.jar
  ```

Le programme génère un fichier `mon_classeur_excel.xlsx` dans le dossier courant.


## Explication du code

Ce programme est un exemple complet et fonctionnel qui montre comment créer un fichier `.xlsx` de zéro en utilisant la bibliothèque **Apache POI**.  
Il crée un classeur avec une feuille contenant un titre stylisé et un tableau de données.


#### 1. Les imports

```java
package com.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.io.IOException;
```

Apache POI permet de manipuler les fichiers Excel en travaillant avec des objets Java qui représentent les éléments du classeur.

#### 2. La classe principale

```java
public class ExcelGenerator {

    public static void main(String[] args) {
        String nomFichier = "mon_classeur_excel.xlsx";
        try {
            // 1. Créer le classeur Excel
            Workbook classeur = new XSSFWorkbook();
            Sheet feuille = classeur.createSheet("Feuille1");
```

`XSSFWorkbook` crée un classeur Excel au format .xlsx. On crée ensuite une feuille nommée "Feuille1".

#### 3. Ajouter un titre

```java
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
```

On crée une ligne et une cellule pour le titre, puis on applique un style avec police en gras et taille 14.

#### 4. Ajouter des données

```java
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
```

On crée un tableau de données et on l'ajoute ligne par ligne. `autoSizeColumn` ajuste automatiquement la largeur des colonnes.

#### 5. Sauvegarder le fichier

```java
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
```

Le classeur est écrit dans un FileOutputStream et fermé proprement.

### Résultat final du classeur généré

Quand nous ouvrons `mon_classeur_excel.xlsx` avec Excel ou LibreOffice, nous pouvons voir :

- Un titre en gras dans la première cellule
- Un tableau avec en-têtes et données d'exemple
- Colonnes ajustées automatiquement

## Activité suggérée

Générez d'abord le fichier mon_classeur_excel.xlsx, renommez-le mon_classeur_excel.zip, puis ouvrez l'archive résultante. Examinez les fichiers XML à l'intérieur.