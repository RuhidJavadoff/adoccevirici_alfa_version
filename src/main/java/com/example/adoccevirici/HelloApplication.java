package com.example.adoccevirici;

import atlantafx.base.theme.PrimerLight;
import javafx.application.Application;
import javafx.application.Platform;
import javafx.collections.FXCollections;
import javafx.geometry.Insets;
import javafx.geometry.Pos;
import javafx.scene.Scene;
import javafx.scene.control.Button;
import javafx.scene.control.Label;
import javafx.scene.control.ListView;
import javafx.scene.layout.VBox;
import javafx.stage.Stage;

import javax.swing.filechooser.FileSystemView;
import java.awt.Desktop;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.Comparator;
import java.util.List;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;

public class HelloApplication extends Application {

    private ListView<String> dateListView;
    private Label statusLabel;
    private Button actionButton;
    private Button viewExportButton;
    private File baseFolder;
    private File lastExportPath = null;

    @Override
    public void start(Stage stage) {
        Application.setUserAgentStylesheet(new PrimerLight().getUserAgentStylesheet());

        String userHome = System.getProperty("user.home");
        baseFolder = new File(userHome, "Downloads/Adoc Emal Fayllari");

        Label titleLabel = new Label("Emal üçün qovluq seçin:");
        titleLabel.setStyle("-fx-font-size: 16px; -fx-font-weight: bold;");

        dateListView = new ListView<>();
        dateListView.setPrefHeight(150);

        actionButton = new Button("Seçilmiş Tarixi Emal Et və Excel Yarat");
        actionButton.setStyle("-fx-font-size: 14px; -fx-pref-width: 300px;");
        actionButton.setDisable(true);

        viewExportButton = new Button("Yekun Hesabata Bax");
        viewExportButton.setStyle("-fx-font-size: 12px;");
        viewExportButton.setVisible(false);

        statusLabel = new Label("Hazır vəziyyətdə.");
        statusLabel.setStyle("-fx-font-size: 14px;");

        refreshDateFoldersList();

        dateListView.getSelectionModel().selectedItemProperty().addListener((obs, oldVal, newVal) -> actionButton.setDisable(newVal == null));

        actionButton.setOnAction(event -> {
            String selectedDate = dateListView.getSelectionModel().getSelectedItem();
            if (selectedDate != null) {
                statusLabel.setText("'" + selectedDate + "' qovluğu emal edilir...");
                viewExportButton.setVisible(false);
                new Thread(() -> {
                    String resultMessage = processAdocFiles(selectedDate);
                    Platform.runLater(() -> statusLabel.setText(resultMessage));
                }).start();
            }
        });

        viewExportButton.setOnAction(event -> {
            if (lastExportPath != null && lastExportPath.exists()) {
                try {
                    Desktop.getDesktop().open(lastExportPath.getParentFile());
                } catch (IOException e) {
                    e.printStackTrace();
                    statusLabel.setText("XƏTA: Qovluq açıla bilmədi.");
                }
            }
        });

        VBox root = new VBox(15, titleLabel, dateListView, actionButton, viewExportButton, statusLabel);
        root.setAlignment(Pos.CENTER);
        root.setPadding(new Insets(20));

        Scene scene = new Scene(root, 500, 420);
        stage.setTitle("Adoc Excel Çevirici v4.0");
        stage.setScene(scene);
        stage.show();
    }

    private void refreshDateFoldersList() {
        List<String> dateFolders = new ArrayList<>();
        if (baseFolder.exists() && baseFolder.isDirectory()) {
            File[] folders = baseFolder.listFiles(File::isDirectory);
            if (folders != null) {
                for (File folder : folders) {
                    if (folder.getName().matches("\\d{4}-\\d{2}-\\d{2}_\\d{2}-\\d{2}-\\d{2}")) {
                        dateFolders.add(folder.getName());
                    }
                }
            }
        }
        dateFolders.sort(Comparator.reverseOrder());
        dateListView.setItems(FXCollections.observableArrayList(dateFolders));
        if (dateFolders.isEmpty()){
            statusLabel.setText("'Adoc Emal Fayllari' qovluğu tapılmadı və ya boşdur.");
            dateListView.setPlaceholder(new Label("Göstərmək üçün tarix/saat qovluğu yoxdur."));
        }
    }

    private String processAdocFiles(String dateFolder) {
        File sourceFolder = new File(baseFolder, dateFolder);
        File desktopFolder = FileSystemView.getFileSystemView().getHomeDirectory();
        File mainExportParentFolder = new File(desktopFolder, "Adoc İxracları");
        mainExportParentFolder.mkdirs();
        File mainOutputFolder = new File(mainExportParentFolder, dateFolder);

        try {
            if (mainOutputFolder.exists()) deleteDirectory(mainOutputFolder);
            mainOutputFolder.mkdirs();
        } catch (Exception e) {
            e.printStackTrace();
            return "XƏTA: İş Masasında qovluq yaradıla bilmədi.";
        }

        int adocCount = 0;
        File[] files = sourceFolder.listFiles();
        if (files == null) return "XƏTA: '" + dateFolder + "' qovluğunu oxumaq mümkün olmadı.";

        System.out.println("Arxivdən çıxarma prosesi başlayır...");
        for (File file : files) {
            if (file.isFile() && file.getName().toLowerCase().endsWith(".adoc")) {
                try {
                    unzipAdocFile(file, mainOutputFolder);
                    adocCount++;
                } catch (Exception e) {
                    e.printStackTrace();
                    return "'" + file.getName() + "' emal edilərkən xəta baş verdi.";
                }
            }
        }
        System.out.println(adocCount + " ədəd .adoc faylı arxivdən çıxarıldı.");

        if (adocCount > 0) {
            try {
                System.out.println("Excel hesabatının yaradılması başlayır...");
                File excelOutputFile = new File(mainOutputFolder, "Hesabat_" + dateFolder + ".xlsx");
                ExcelConverter converter = new ExcelConverter();
                converter.createExcelReport(mainOutputFolder, excelOutputFile);

                lastExportPath = excelOutputFile;
                Platform.runLater(() -> viewExportButton.setVisible(true));
                return "Excel hesabatı uğurla yaradıldı.";
            } catch (Exception e) {
                e.printStackTrace();
                return "Excel faylı yaradılarkən xəta baş verdi.";
            }
        } else {
            return "Seçilmiş qovluqda yeni .adoc faylı tapılmadı.";
        }
    }

    private File unzipAdocFile(File adocFile, File destinationFolder) throws IOException {
        String fileName = adocFile.getName();
        String folderName = fileName.substring(0, fileName.lastIndexOf('.'));
        File outputFolder = new File(destinationFolder, folderName);
        if (!outputFolder.mkdirs() && !outputFolder.isDirectory()) {
            throw new IOException("Qovluq yaradıla bilmədi: " + outputFolder);
        }
        byte[] buffer = new byte[1024];
        try (ZipInputStream zis = new ZipInputStream(new FileInputStream(adocFile))) {
            ZipEntry zipEntry = zis.getNextEntry();
            while (zipEntry != null) {
                File newFile = new File(outputFolder, zipEntry.getName());
                if (zipEntry.isDirectory()) {
                    newFile.mkdirs();
                } else {
                    File parent = newFile.getParentFile();
                    if (parent != null) parent.mkdirs();
                    try (FileOutputStream fos = new FileOutputStream(newFile)) {
                        int len;
                        while ((len = zis.read(buffer)) > 0) fos.write(buffer, 0, len);
                    }
                }
                zipEntry = zis.getNextEntry();
            }
            zis.closeEntry();
        }
        return outputFolder;
    }

    private boolean deleteDirectory(File directory) {
        File[] allContents = directory.listFiles();
        if (allContents != null) {
            for (File file : allContents) {
                deleteDirectory(file);
            }
        }
        return directory.delete();
    }

    public static void main(String[] args) {
        launch();
    }
}
