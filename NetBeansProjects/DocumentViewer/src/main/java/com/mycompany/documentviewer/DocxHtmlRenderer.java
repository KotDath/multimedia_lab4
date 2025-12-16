package com.mycompany.documentviewer;

import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import java.util.Objects;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableCell;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTBr;

/**
 * Minimal DOCX to HTML renderer that preserves highlight color.
 */
public final class DocxHtmlRenderer {

    private DocxHtmlRenderer() {
    }

    public static String toHtml(Path path) throws IOException {
        try (InputStream input = Files.newInputStream(path);
             XWPFDocument document = new XWPFDocument(input)) {
            StringBuilder sb = new StringBuilder();
            sb.append("<html><body>");

            renderParagraphs(document.getParagraphs(), sb);

            for (XWPFTable table : document.getTables()) {
                renderTable(table, sb);
            }

            sb.append("</body></html>");
            return sb.toString();
        }
    }

    private static void renderParagraphs(List<XWPFParagraph> paragraphs, StringBuilder sb) {
        for (XWPFParagraph paragraph : paragraphs) {
            sb.append("<p>");
            for (XWPFRun run : paragraph.getRuns()) {
                appendRun(sb, run);
            }
            sb.append("</p>");
        }
    }

    private static void renderTable(XWPFTable table, StringBuilder sb) {
        sb.append("<table border=\"1\" style=\"border-collapse:collapse;\">");
        for (XWPFTableRow row : table.getRows()) {
            sb.append("<tr>");
            for (XWPFTableCell cell : row.getTableCells()) {
                sb.append("<td>");
                renderParagraphs(cell.getParagraphs(), sb);
                for (XWPFTable nested : cell.getTables()) {
                    renderTable(nested, sb);
                }
                sb.append("</td>");
            }
            sb.append("</tr>");
        }
        sb.append("</table>");
    }

    private static void appendRun(StringBuilder sb, XWPFRun run) {
        String text = Objects.toString(run.getText(0), "");
        String escaped = escape(text);

        // Append line breaks contained in the run
        if (run.getCTR().sizeOfBrArray() > 0) {
            for (CTBr ignored : run.getCTR().getBrList()) {
                escaped = escaped + "<br/>";
            }
        }

        String highlight = null;
        if (run.getTextHightlightColor() != null) {
            highlight = run.getTextHightlightColor().toString();
        }
        if (highlight != null && !highlight.isBlank()) {
            sb.append("<span style=\"background-color:")
                    .append(highlight)
                    .append("\">")
                    .append(escaped)
                    .append("</span>");
        } else {
            sb.append(escaped);
        }
    }

    private static String escape(String text) {
        return text.replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
                .replace("\"", "&quot;");
    }
}
