package com.example.docxhighlighter;

import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;
import java.util.Objects;
import java.util.stream.Collectors;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableCell;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTRPr;

public class DocxHighlighter {

    public static void main(String[] args) throws Exception {
        if (args.length < 2) {
            System.err.println("Usage: java -jar docx-highlighter.jar <input.docx> <substring> [more substrings...]");
            System.exit(1);
        }

        Path source = Paths.get(args[0]);
        if (!Files.exists(source) || !Files.isRegularFile(source)) {
            System.err.println("Input file not found: " + source);
            System.exit(1);
        }

        List<String> terms = new ArrayList<>();
        for (int i = 1; i < args.length; i++) {
            if (!args[i].isBlank()) {
                terms.add(args[i]);
            }
        }
        if (terms.isEmpty()) {
            System.err.println("At least one non-empty substring must be provided.");
            System.exit(1);
        }

        Path target = buildCopyPath(source);
        highlightFile(source, target, terms);
        System.out.println("Created: " + target.toAbsolutePath());
    }

    private static void highlightFile(Path source, Path target, List<String> terms) throws IOException {
        try (InputStream in = Files.newInputStream(source);
             XWPFDocument document = new XWPFDocument(in)) {

            for (String term : terms) {
                highlightDocument(document, term);
            }

            try (OutputStream out = Files.newOutputStream(target)) {
                document.write(out);
            }
        }
    }

    private static void highlightDocument(XWPFDocument document, String term) {
        if (term == null || term.isBlank()) {
            return;
        }
        for (XWPFParagraph paragraph : document.getParagraphs()) {
            highlightParagraph(paragraph, term);
        }
        for (XWPFTable table : document.getTables()) {
            table.getRows().forEach(row ->
                    row.getTableCells().forEach(cell ->
                            cell.getParagraphs().forEach(p -> highlightParagraph(p, term))));
        }
        // Also highlight paragraphs inside nested tables/cells
        document.getTables().forEach(table ->
                table.getRows().forEach(row ->
                        row.getTableCells().forEach(cell ->
                                cell.getTables().forEach(nested ->
                                        nested.getRows().forEach(r ->
                                                r.getTableCells().forEach(c ->
                                                        c.getParagraphs().forEach(p -> highlightParagraph(p, term))))))));
    }

    private static void highlightParagraph(XWPFParagraph paragraph, String term) {
        List<XWPFRun> originalRuns = new ArrayList<>(paragraph.getRuns());
        if (originalRuns.isEmpty()) {
            return;
        }

        List<RunSlice> slices = new ArrayList<>();
        StringBuilder allText = new StringBuilder();
        for (XWPFRun run : originalRuns) {
            String text = run.getText(0);
            text = text == null ? "" : text;
            slices.add(new RunSlice(text, copyRPr(run)));
            allText.append(text);
        }

        String paragraphText = allText.toString();
        List<Match> matches = findMatches(paragraphText, term);
        if (matches.isEmpty()) {
            return;
        }

        // Clear paragraph runs; we will rebuild them in order.
        for (int i = paragraph.getRuns().size() - 1; i >= 0; i--) {
            paragraph.removeRun(i);
        }

        int globalPos = 0;
        for (RunSlice slice : slices) {
            int localPos = 0;
            int sliceEnd = globalPos + slice.text.length();
            List<Match> overlapping = new ArrayList<>();
            for (Match m : matches) {
                if (m.start < sliceEnd && m.end > globalPos) {
                    overlapping.add(m);
                }
            }

            for (Match match : overlapping) {
                int relStart = Math.max(0, match.start - globalPos);
                int relEnd = Math.min(slice.text.length(), match.end - globalPos);
                if (relStart > localPos) {
                    addRun(paragraph, slice, slice.text.substring(localPos, relStart), false);
                }
                addRun(paragraph, slice, slice.text.substring(relStart, relEnd), true);
                localPos = relEnd;
            }
            if (localPos < slice.text.length()) {
                addRun(paragraph, slice, slice.text.substring(localPos), false);
            }
            globalPos = sliceEnd;
        }
    }

    private static void addRun(XWPFParagraph paragraph, RunSlice source, String text, boolean highlight) {
        if (text.isEmpty()) {
            return;
        }
        XWPFRun run = paragraph.createRun();
        if (source.rprCopy != null) {
            run.getCTR().setRPr((CTRPr) source.rprCopy.copy());
        }
        run.setText(text);
        if (highlight) {
            run.setTextHighlightColor("yellow");
        }
    }

    private static CTRPr copyRPr(XWPFRun run) {
        CTRPr rpr = run.getCTR().getRPr();
        return rpr == null ? null : (CTRPr) rpr.copy();
    }

    private static List<Match> findMatches(String text, String term) {
        List<Match> matches = new ArrayList<>();
        String haystack = text.toLowerCase(Locale.ROOT);
        String needle = term.toLowerCase(Locale.ROOT);
        int idx = haystack.indexOf(needle);
        while (idx != -1) {
            matches.add(new Match(idx, idx + needle.length()));
            idx = haystack.indexOf(needle, idx + needle.length());
        }
        return matches;
    }

    private static Path buildCopyPath(Path source) {
        String fileName = source.getFileName().toString();
        int dot = fileName.lastIndexOf('.');
        String base = (dot > 0) ? fileName.substring(0, dot) : fileName;
        String ext = (dot > 0) ? fileName.substring(dot) : "";
        String copyName = base + "_copy" + ext;
        return source.resolveSibling(copyName);
    }

    private record RunSlice(String text, CTRPr rprCopy) {
        private RunSlice {
            text = text == null ? "" : text;
        }
    }

    private record Match(int start, int end) {
    }
}
