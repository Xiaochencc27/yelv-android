package com.yelv.thesisformatter.docimport;

import org.apache.poi.hwpf.HWPFDocument;
import org.apache.poi.hwpf.model.FieldsDocumentPart;
import org.apache.poi.hwpf.model.FontTable;
import org.apache.poi.hwpf.model.SEPX;
import org.apache.poi.hwpf.model.StyleDescription;
import org.apache.poi.hwpf.model.StyleSheet;
import org.apache.poi.hwpf.usermodel.CharacterProperties;
import org.apache.poi.hwpf.usermodel.CharacterRun;
import org.apache.poi.hwpf.usermodel.Fields;
import org.apache.poi.hwpf.usermodel.LineSpacingDescriptor;
import org.apache.poi.hwpf.usermodel.Paragraph;
import org.apache.poi.hwpf.usermodel.Range;
import org.apache.poi.hwpf.usermodel.SectionProperties;
import org.apache.poi.hwpf.usermodel.Table;
import org.apache.poi.hwpf.usermodel.TableCell;
import org.apache.poi.hwpf.usermodel.TableRow;

import java.io.FileInputStream;
import java.io.IOException;
import java.lang.reflect.Field;
import java.util.ArrayList;
import java.util.Collections;
import java.util.Comparator;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

/**
 * Extracts the formatting parameters we need from a Word 97-2003 binary .doc.
 * Returned JSON is deliberately docx-like so the Python side can rebuild a
 * temporary .docx and reuse the existing template-inference pipeline.
 */
public final class DocFormatExtractor {
    private static final Field RUN_PROPS_FIELD = findRunPropertiesField();

    private DocFormatExtractor() {}

    public static String extract(String path) throws IOException {
        return extract(path, false);
    }

    public static String extractAll(String path) throws IOException {
        return extract(path, true);
    }

    private static String extract(String path, boolean includeAllTables) throws IOException {
        try (HWPFDocument document = new HWPFDocument(new FileInputStream(path))) {
            return json(extractDocument(document, includeAllTables));
        }
    }

    private static Field findRunPropertiesField() {
        try {
            Field field = CharacterRun.class.getDeclaredField("_props");
            field.setAccessible(true);
            return field;
        } catch (Throwable ignored) {
            return null;
        }
    }

    private static Map<String, Object> extractDocument(HWPFDocument document, boolean includeAllTables) {
        Map<String, Object> result = new LinkedHashMap<>();
        List<String> warnings = new ArrayList<>();
        Range range = document.getRange();
        StyleSheet styleSheet = document.getStyleSheet();
        Fields fields = document.getFields();
        List<org.apache.poi.hwpf.usermodel.Field> fieldList = new ArrayList<>();
        FontTable fontTable = document.getFontTable();
        if (fields != null) {
            try {
                fieldList.addAll(fields.getFields(FieldsDocumentPart.MAIN));
            } catch (Throwable ignored) {
                // A malformed field table should not stop body extraction.
            }
        }
        Collections.sort(fieldList, new Comparator<org.apache.poi.hwpf.usermodel.Field>() {
            @Override public int compare(org.apache.poi.hwpf.usermodel.Field a, org.apache.poi.hwpf.usermodel.Field b) {
                return Integer.compare(a.getFieldStartOffset(), b.getFieldStartOffset());
            }
        });
        result.put("page", extractPage(document));
        List<Map<String, Object>> blocks = new ArrayList<>();
        if (document.getSectionTable() == null || document.getSectionTable().getSections().isEmpty()) {
            warnings.add("文档没有读到的节属性，页面参数沿用内置默认。");
        }
        for (int i = 0; i < range.numParagraphs(); i++) {
            Paragraph paragraph = range.getParagraph(i);
            if (paragraph.isInTable()) {
                Table table = range.getTable(paragraph);
                if (table != null) {
                    if (includeAllTables || looksLikeCoverTable(table)) {
                        blocks.add(extractTable(table, range, fieldList, fontTable));
                    }
                    int tableEnd = table.getEndOffset();
                    while (i + 1 < range.numParagraphs()
                            && range.getParagraph(i + 1).getStartOffset() < tableEnd) {
                        i++;
                    }
                    continue;
                }
            }
            Map<String, Object> block = extractParagraph(paragraph, range, fieldList, styleSheet, fontTable, warnings);
            if (block != null) {
                blocks.add(block);
            }
        }
        result.put("blocks", blocks);
        result.put("warnings", warnings);
        return result;
    }

    private static Map<String, Object> extractPage(HWPFDocument document) {
        if (document.getSectionTable() == null || document.getSectionTable().getSections().isEmpty()) {
            return null;
        }
        List<SEPX> sections = document.getSectionTable().getSections();
        int bestIndex = 0;
        int bestLength = -1;
        try {
            Range range = document.getRange();
            for (int i = 0; i < range.numSections() && i < sections.size(); i++) {
                int length = range.getSection(i).text().length();
                if (length > bestLength) {
                    bestLength = length;
                    bestIndex = i;
                }
            }
        } catch (Throwable ignored) {
            // Keep the first section when section lengths cannot be read.
        }
        SEPX sepx = sections.get(bestIndex);
        SectionProperties props = sepx.getSectionProperties();
        if (props == null) {
            return null;
        }
        Map<String, Object> page = new LinkedHashMap<>();
        page.put("pageWidthTwips", props.getXaPage());
        page.put("pageHeightTwips", props.getYaPage());
        page.put("marginTopTwips", props.getDyaTop());
        page.put("marginBottomTwips", props.getDyaBottom());
        page.put("marginLeftTwips", props.getDxaLeft());
        page.put("marginRightTwips", props.getDxaRight());
        page.put("headerTwips", props.getDyaHdrTop());
        page.put("footerTwips", props.getDyaHdrBottom());
        return page;
    }

    private static boolean looksLikeCoverTable(Table table) {
        int labels = 0;
        for (int rowIndex = 0; rowIndex < table.numRows(); rowIndex++) {
            TableRow row = table.getRow(rowIndex);
            for (int cellIndex = 0; cellIndex < row.numCells(); cellIndex++) {
                String text = cleanText(row.getCell(cellIndex).text());
                text = text.replaceAll("\\s+", "");
                if (text.matches("^(题目|作者|学号|所属学院|专业年级|指导教师|完成时间|姓名|职称)[:：]?$")) {
                    labels++;
                }
            }
        }
        return labels >= 2;
    }

    private static Map<String, Object> extractTable(Table table, Range overallRange, List<org.apache.poi.hwpf.usermodel.Field> fields, FontTable fontTable) {
        Map<String, Object> block = new LinkedHashMap<>();
        block.put("type", "table");
        List<Map<String, Object>> rows = new ArrayList<>();
        for (int rowIndex = 0; rowIndex < table.numRows(); rowIndex++) {
            TableRow row = table.getRow(rowIndex);
            List<Map<String, Object>> cells = new ArrayList<>();
            for (int cellIndex = 0; cellIndex < row.numCells(); cellIndex++) {
                TableCell cell = row.getCell(cellIndex);
                Map<String, Object> cellData = new LinkedHashMap<>();
                List<Map<String, Object>> paragraphs = new ArrayList<>();
                for (int pIndex = 0; pIndex < cell.numParagraphs(); pIndex++) {
                    Paragraph paragraph = cell.getParagraph(pIndex);
                    Map<String, Object> paragraphData = extractParagraph(paragraph, overallRange, fields, null, fontTable, null);
                    if (paragraphData != null) {
                        paragraphs.add(paragraphData);
                    }
                }
                cellData.put("paragraphs", paragraphs);
                cellData.put("width", cell.getWidth());
                if (cell.isFirstMerged()) cellData.put("hMerge", "restart");
                else if (cell.isMerged()) cellData.put("hMerge", "continue");
                if (cell.isFirstVerticallyMerged()) cellData.put("vMerge", "restart");
                else if (cell.isVerticallyMerged()) cellData.put("vMerge", "continue");
                cells.add(cellData);
            }
            Map<String, Object> rowData = new LinkedHashMap<>();
            rowData.put("cells", cells);
            rowData.put("height", row.getRowHeight());
            rowData.put("header", row.isTableHeader());
            rowData.put("cantSplit", row.cantSplit());
            rows.add(rowData);
        }
        block.put("rows", rows);
        return block;
    }

    private static Map<String, Object> extractParagraph(Paragraph paragraph, Range overallRange,
                                                        List<org.apache.poi.hwpf.usermodel.Field> fields, StyleSheet styleSheet,
                                                        FontTable fontTable, List<String> warnings) {
        String raw = paragraph.text() == null ? "" : paragraph.text();
        String display = displayText(paragraph, overallRange, fields);
        String text = cleanText(display);
        if (text.isEmpty()) {
            return null;
        }
        Map<String, Object> block = new LinkedHashMap<>();
        block.put("type", "paragraph");
        block.put("text", text);
        block.put("style", styleName(styleSheet, paragraph.getStyleIndex()));
        block.put("alignment", alignment(paragraph.getJustification()));
        block.put("spaceBeforeTwips", paragraph.getSpacingBefore());
        block.put("spaceAfterTwips", paragraph.getSpacingAfter());
        block.put("firstLineIndentTwips", paragraph.getFirstLineIndent());
        block.put("leftIndentTwips", paragraph.getIndentFromLeft());
        block.put("lineSpacing", lineSpacing(paragraph.getLineSpacing()));
        boolean hasField = containsField(paragraph, fields) || raw.indexOf('\u0013') >= 0 || raw.indexOf('\u0014') >= 0 || raw.indexOf('\u0015') >= 0;
        List<Map<String, Object>> runs = new ArrayList<>();
        if (hasField) {
            RunStyle firstStyle = firstRunStyle(paragraph, fontTable);
            Map<String, Object> run = runData(text, firstStyle, raw);
            if (run != null) runs.add(run);
        } else {
            for (int i = 0; i < paragraph.numCharacterRuns(); i++) {
                CharacterRun characterRun = paragraph.getCharacterRun(i);
                String runText = cleanText(characterRun.text());
                if (runText.isEmpty()) continue;
                RunStyle runStyle = new RunStyle(characterRun, fontTable);
                Map<String, Object> run = runData(runText, runStyle, "");
                if (run != null) runs.add(run);
            }
        }
        if (warnings != null && RUN_PROPS_FIELD == null && hasCjk(text)) {
            addWarning(warnings, "无法读取东亚字体，已使用西文字体替代。");
        }
        block.put("runs", runs);
        return block;
    }

    private static boolean containsField(Paragraph paragraph, List<org.apache.poi.hwpf.usermodel.Field> fields) {
        int start = paragraph.getStartOffset();
        int end = paragraph.getEndOffset();
        for (org.apache.poi.hwpf.usermodel.Field field : fields) {
            if (field.getFieldStartOffset() >= start && field.getFieldStartOffset() < end) {
                return true;
            }
        }
        return false;
    }

    private static String displayText(Paragraph paragraph, Range overallRange, List<org.apache.poi.hwpf.usermodel.Field> fields) {
        String raw = paragraph.text() == null ? "" : paragraph.text();
        StringBuilder builder = new StringBuilder(raw);
        List<org.apache.poi.hwpf.usermodel.Field> replacements = new ArrayList<>();
        for (org.apache.poi.hwpf.usermodel.Field field : fields) {
            if (field.getFieldStartOffset() >= paragraph.getStartOffset()
                    && field.getFieldStartOffset() < paragraph.getEndOffset()) {
                replacements.add(field);
            }
        }
        Collections.sort(replacements, new Comparator<org.apache.poi.hwpf.usermodel.Field>() {
            @Override public int compare(org.apache.poi.hwpf.usermodel.Field a, org.apache.poi.hwpf.usermodel.Field b) {
                return Integer.compare(b.getFieldStartOffset(), a.getFieldStartOffset());
            }
        });
        for (org.apache.poi.hwpf.usermodel.Field field : replacements) {
            int start = field.getFieldStartOffset() - paragraph.getStartOffset();
            int end = field.getFieldEndOffset() - paragraph.getStartOffset();
            if (start < 0 || start > builder.length()) continue;
            end = Math.min(end, builder.length());
            if (end <= start) continue;
            String result = "";
            try {
                Range second = field.secondSubrange(overallRange);
                if (second != null && second.text() != null) result = second.text();
            } catch (Throwable ignored) {
                // Keep the raw field text; cleanText still removes field control chars.
            }
            builder.replace(start, end, result);
        }
        return builder.toString();
    }

    private static String cleanText(String value) {
        if (value == null) return "";
        StringBuilder out = new StringBuilder(value.length());
        for (int i = 0; i < value.length(); i++) {
            char ch = value.charAt(i);
            if (ch == '\t') {
                out.append(ch);
            } else if (ch == '\r' || ch == '\n' || ch == '\u000b' || ch == '\u000c') {
                // Paragraph and soft line breaks are emitted as separate paragraphs.
            } else if (ch < 0x20 || ch == 0x7f) {
                // Field marks, cell marks and other binary control codes.
            } else {
                out.append(ch);
            }
        }
        return out.toString().trim();
    }

    private static String styleName(StyleSheet styleSheet, short styleIndex) {
        if (styleSheet == null) return "";
        try {
            StyleDescription description = styleSheet.getStyleDescription(styleIndex);
            if (description != null && description.getName() != null) return description.getName();
        } catch (Throwable ignored) {
            // Unknown style indexes are treated as Normal.
        }
        return "";
    }

    private static String alignment(int justification) {
        switch (justification) {
            case 1: return "center";
            case 2: return "right";
            case 3: return "both";
            case 0:
            default: return "left";
        }
    }

    private static Map<String, Object> lineSpacing(LineSpacingDescriptor descriptor) {
        if (descriptor == null || descriptor.isEmpty()) return null;
        int raw = descriptor.toInt();
        int dyaLine = (short) (raw & 0xffff);
        int multi = (raw >>> 16) & 0xffff;
        Map<String, Object> spacing = new LinkedHashMap<>();
        if (multi != 0) {
            spacing.put("mode", "multiple");
            spacing.put("value", Math.abs(dyaLine) / 240.0);
        } else if (dyaLine != 0) {
            spacing.put("mode", "exact");
            spacing.put("value", Math.abs(dyaLine) / 20.0);
        } else {
            return null;
        }
        return spacing;
    }

    private static boolean hasCjk(String text) {
        for (int i = 0; i < text.length(); i++) {
            char ch = text.charAt(i);
            if (ch >= '\u4e00' && ch <= '\u9fff') return true;
        }
        return false;
    }

    private static void addWarning(List<String> warnings, String message) {
        if (warnings != null && !warnings.contains(message)) warnings.add(message);
    }

    private static RunStyle firstRunStyle(Paragraph paragraph, FontTable fontTable) {
        for (int i = 0; i < paragraph.numCharacterRuns(); i++) {
            CharacterRun run = paragraph.getCharacterRun(i);
            String text = cleanText(run.text());
            if (!text.isEmpty()) return new RunStyle(run, fontTable);
        }
        return null;
    }

    private static Map<String, Object> runData(String text, RunStyle style, String raw) {
        if (text == null || text.isEmpty()) return null;
        Map<String, Object> run = new LinkedHashMap<>();
        run.put("text", text);
        if (style != null) {
            run.put("font", style.asciiFont);
            run.put("eastAsiaFont", style.eastAsiaFont);
            if (style.sizePt != null) run.put("sizePt", style.sizePt);
            run.put("bold", style.bold);
        }
        return run;
    }

    private static final class RunStyle {
        final String asciiFont;
        final String eastAsiaFont;
        final Double sizePt;
        final boolean bold;

        RunStyle(CharacterRun run, FontTable fontTable) {
            String ascii = null;
            try { ascii = run.getFontName(); } catch (Throwable ignored) {}
            this.asciiFont = ascii;
            String eastAsia = null;
            try {
                if (RUN_PROPS_FIELD != null && fontTable != null) {
                    CharacterProperties props = (CharacterProperties) RUN_PROPS_FIELD.get(run);
                    if (props != null) {
                        eastAsia = fontTable.getMainFont(props.getFtcFE());
                    }
                }
            } catch (Throwable ignored) {}
            this.eastAsiaFont = eastAsia != null && !eastAsia.isEmpty() ? eastAsia : ascii;
            Double size = null;
            try {
                size = (double) run.getFontSize();
            } catch (Throwable ignored) {}
            this.sizePt = size == null ? null : (size <= 0 ? null : size / 2.0);
            boolean bold = false;
            try { bold = run.isBold(); } catch (Throwable ignored) {}
            this.bold = bold;
        }
    }

    private static String json(Object value) {
        StringBuilder out = new StringBuilder();
        writeJson(out, value);
        return out.toString();
    }

    @SuppressWarnings("unchecked")
    private static void writeJson(StringBuilder out, Object value) {
        if (value == null) {
            out.append("null");
        } else if (value instanceof String) {
            writeString(out, (String) value);
        } else if (value instanceof Number || value instanceof Boolean) {
            out.append(value.toString());
        } else if (value instanceof Map) {
            out.append('{');
            boolean first = true;
            for (Map.Entry<String, Object> entry : ((Map<String, Object>) value).entrySet()) {
                if (!first) out.append(',');
                first = false;
                writeString(out, entry.getKey());
                out.append(':');
                writeJson(out, entry.getValue());
            }
            out.append('}');
        } else if (value instanceof Iterable) {
            out.append('[');
            boolean first = true;
            for (Object item : (Iterable<Object>) value) {
                if (!first) out.append(',');
                first = false;
                writeJson(out, item);
            }
            out.append(']');
        } else {
            writeString(out, String.valueOf(value));
        }
    }

    private static void writeString(StringBuilder out, String value) {
        out.append('"');
        for (int i = 0; i < value.length(); i++) {
            char ch = value.charAt(i);
            switch (ch) {
                case '"': out.append("\\\""); break;
                case '\\': out.append("\\\\"); break;
                case '\b': out.append("\\b"); break;
                case '\f': out.append("\\f"); break;
                case '\n': out.append("\\n"); break;
                case '\r': out.append("\\r"); break;
                case '\t': out.append("\\t"); break;
                default:
                    if (ch < 0x20) out.append(String.format("\\u%04x", (int) ch));
                    else out.append(ch);
            }
        }
        out.append('"');
    }
}
