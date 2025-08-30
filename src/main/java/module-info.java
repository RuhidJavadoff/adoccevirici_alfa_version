module com.example.adoccevirici {
    requires javafx.controls;
    requires javafx.fxml;
    requires atlantafx.base;
    requires java.desktop;

    // YENİ ƏLAVƏ EDİLDİ: PDF fayllarını oxumaq üçün icazə
    requires org.apache.pdfbox;

    // YENİ ƏLAVƏ EDİLDİ: Excel fayllarını yaratmaq üçün icazə
    requires org.apache.poi.ooxml;
    // YENİ ƏLAVƏ EDİLDİ
    requires tabula;
    requires org.slf4j; // Tabula-nın daxili logger-i üçün

    opens com.example.adoccevirici to javafx.fxml;
    exports com.example.adoccevirici;
}