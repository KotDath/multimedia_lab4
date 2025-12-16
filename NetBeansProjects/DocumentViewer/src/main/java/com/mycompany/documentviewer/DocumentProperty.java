package com.mycompany.documentviewer;

import java.util.LinkedHashMap;
import java.util.Map;
import java.util.stream.Collectors;
import org.apache.tika.metadata.Metadata;

/**
 * Lightweight wrapper over Tika Metadata to expose document properties.
 */
public class DocumentProperty {

    private final Metadata metadata;

    public DocumentProperty(Metadata metadata) {
        this.metadata = metadata;
    }

    public String title() {
        return valueOrEmpty(Metadata.TITLE);
    }

    public String author() {
        return valueOrEmpty(Metadata.AUTHOR);
    }

    public String subject() {
        return valueOrEmpty(Metadata.SUBJECT);
    }

    public String creationDate() {
        return firstNonEmpty(
                metadata.get("Creation-Date"),
                metadata.get(Metadata.CREATION_DATE),
                metadata.get(Metadata.DATE));
    }

    public String pageCount() {
        return firstNonEmpty(
                metadata.get("meta:page-count"),
                metadata.get("Page-Count"),
                metadata.get("xmpTPg:NPages"));
    }

    public String toMultiLineString() {
        Map<String, String> ordered = new LinkedHashMap<>();
        ordered.put("Название", title());
        ordered.put("Автор", author());
        ordered.put("Тема", subject());
        ordered.put("Создан", creationDate());
        ordered.put("Страниц", pageCount());

        String payload = ordered.entrySet()
                .stream()
                .filter(e -> !e.getValue().isBlank())
                .map(e -> e.getKey() + ": " + e.getValue())
                .collect(Collectors.joining("\n"));

        return payload.isBlank() ? "Метаданные не найдены." : payload;
    }

    private String valueOrEmpty(String key) {
        String value = metadata.get(key);
        return value != null ? value : "";
    }

    private String firstNonEmpty(String... values) {
        for (String value : values) {
            if (value != null && !value.isBlank()) {
                return value;
            }
        }
        return "";
    }
}
