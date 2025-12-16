package com.mycompany.documentviewer;

import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import javafx.event.ActionEvent;
import javafx.fxml.FXML;
import javafx.scene.control.Alert;
import javafx.scene.control.Alert.AlertType;
import javafx.scene.control.MenuItem;
import javafx.scene.web.HTMLEditor;
import javafx.stage.FileChooser;
import javafx.stage.Window;
import org.apache.tika.exception.TikaException;
import org.apache.tika.metadata.Metadata;
import org.apache.tika.parser.AutoDetectParser;
import org.apache.tika.parser.ParseContext;
import org.apache.tika.parser.Parser;
import org.apache.tika.sax.ToHTMLContentHandler;
import org.xml.sax.SAXException;

public class DocumentController {

    @FXML
    private HTMLEditor htmlEditor;

    @FXML
    private MenuItem openMenuItem;

    private final Parser parser = new AutoDetectParser();

    @FXML
    private void onOpenFile(ActionEvent event) {
        FileChooser chooser = new FileChooser();
        chooser.setTitle("Открыть DOCX файл");
        chooser.getExtensionFilters().addAll(
                new FileChooser.ExtensionFilter("Документы Word (*.docx)", "*.docx"),
                new FileChooser.ExtensionFilter("Все файлы", "*.*")
        );

        Window window = openMenuItem.getParentPopup().getOwnerWindow();
        File file = chooser.showOpenDialog(window);
        if (file == null) {
            return;
        }

        try {
            DocumentParseResult result = parseDocx(file.toPath());
            htmlEditor.setHtmlText(result.html);
            showInfo("Свойства документа", result.properties.toMultiLineString());
        } catch (IOException | TikaException | SAXException ex) {
            showError("Не удалось открыть файл", ex.getMessage());
        }
    }

    private DocumentParseResult parseDocx(Path path) throws IOException, TikaException, SAXException {
        if (isDocx(path)) {
            Metadata metadata = parseDocxMetadata(path);
            String html = DocxHtmlRenderer.toHtml(path);
            return new DocumentParseResult(html, new DocumentProperty(metadata));
        }

        try (InputStream input = Files.newInputStream(path)) {
            Metadata metadata = new Metadata();
            ToHTMLContentHandler handler = new ToHTMLContentHandler();
            ParseContext context = new ParseContext();
            parser.parse(input, handler, metadata, context);
            return new DocumentParseResult(handler.toString(), new DocumentProperty(metadata));
        }
    }

    private Metadata parseDocxMetadata(Path path) throws IOException {
        try (InputStream input = Files.newInputStream(path);
             org.apache.poi.xwpf.usermodel.XWPFDocument doc = new org.apache.poi.xwpf.usermodel.XWPFDocument(input)) {

            org.apache.poi.ooxml.POIXMLProperties props = doc.getProperties();
            org.apache.poi.ooxml.POIXMLProperties.CoreProperties core = props.getCoreProperties();
            org.apache.poi.ooxml.POIXMLProperties.ExtendedProperties ext = props.getExtendedProperties();

            Metadata metadata = new Metadata();
            if (core.getTitle() != null) {
                metadata.set(Metadata.TITLE, core.getTitle());
            }
            if (core.getCreator() != null) {
                metadata.set(Metadata.AUTHOR, core.getCreator());
            }
            if (core.getSubject() != null) {
                metadata.set(Metadata.SUBJECT, core.getSubject());
            }
            if (core.getCreated() != null) {
                metadata.set(Metadata.CREATION_DATE, core.getCreated().toString());
            }
            if (ext != null) {
                int pages = ext.getUnderlyingProperties().getPages();
                if (pages > 0) {
                    metadata.set("meta:page-count", String.valueOf(pages));
                }
            }
            return metadata;
        }
    }

    private boolean isDocx(Path path) {
        String name = path.getFileName().toString().toLowerCase();
        return name.endsWith(".docx");
    }

    private void showError(String header, String content) {
        Alert alert = new Alert(AlertType.ERROR);
        alert.setTitle("Ошибка");
        alert.setHeaderText(header);
        alert.setContentText(content);
        alert.showAndWait();
    }

    private void showInfo(String header, String content) {
        Alert alert = new Alert(AlertType.INFORMATION);
        alert.setTitle("Информация");
        alert.setHeaderText(header);
        alert.setContentText(content);
        alert.showAndWait();
    }

    private static final class DocumentParseResult {
        private final String html;
        private final DocumentProperty properties;

        private DocumentParseResult(String html, DocumentProperty properties) {
            this.html = html;
            this.properties = properties;
        }
    }
}
