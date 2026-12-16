package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertSame;

import java.math.BigDecimal;
import java.nio.file.Path;
import java.time.Duration;
import java.time.Instant;
import java.util.Date;
import java.util.zip.ZipFile;
import javax.xml.parsers.DocumentBuilderFactory;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.w3c.dom.Element;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.enums.FormulaError;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;

class WorksheetWriterTest {
    private static final String SPREADSHEET_NAMESPACE = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    @Test
    @DisplayName("getWorkbook returns the workbook assigned through setWorkbook")
    void workbookGetSetTest() {
        WorksheetWriter writer = new WorksheetWriter();
        Workbook workbook = new Workbook("sheet1");

        writer.setWorkbook(workbook);

        assertSame(workbook, writer.getWorkbook());
    }

    @Test
    @DisplayName("getCurrentWorksheet returns the worksheet assigned through setCurrentWorksheet")
    void currentWorksheetGetSetTest() {
        PluginLoader.initialize();
        WorksheetWriter writer = new WorksheetWriter();
        Worksheet worksheet = new Workbook("sheet1").getCurrentWorksheet();

        writer.setCurrentWorksheet(worksheet);

        assertSame(worksheet, writer.getCurrentWorksheet());
    }

    @ParameterizedTest
    @DisplayName("The worksheet writer infers the cached formula value type when it is DEFAULT")
    @CsvSource(
            {
                    "NONE, , , ",
                    "BOOL, true, b, 1",
                    "BOOL, false, b, 0",
                    "BYTE, 2, , 2",
                    "DECIMAL, 12.50, , 12.50",
                    "DOUBLE, 0.125, , 0.125",
                    "FLOAT, 1.5, , 1.5",
                    "INTEGER, 2, , 2",
                    "LONG, 2147483648, , 2147483648",
                    "SHORT, 128, , 128",
                    "DATE, 2026-07-30T00:00:00Z, , 46233",
                    "TIME, PT12H, , 0.5",
                    "ERROR, DIVISION_BY_ZERO, e, #DIV/0!",
                    "STRING, 0, str, 0"
            }
    )
    void inferCachedFormulaValueTypeTest(
            String cacheKind, String rawValue, String expectedXmlType, String expectedXmlValue,
            @TempDir Path directory
    ) throws Exception {
        Object cachedValue = switch (cacheKind) {
            case "NONE" -> null;
            case "BOOL" -> Boolean.valueOf(rawValue);
            case "BYTE" -> Byte.valueOf(rawValue);
            case "DECIMAL" -> new BigDecimal(rawValue);
            case "DOUBLE" -> Double.valueOf(rawValue);
            case "FLOAT" -> Float.valueOf(rawValue);
            case "INTEGER" -> Integer.valueOf(rawValue);
            case "LONG" -> Long.valueOf(rawValue);
            case "SHORT" -> Short.valueOf(rawValue);
            case "DATE" -> Date.from(Instant.parse(rawValue));
            case "TIME" -> Duration.parse(rawValue);
            case "ERROR" -> FormulaError.valueOf(rawValue);
            case "STRING" -> rawValue;
            default -> throw new IllegalArgumentException("Unknown cache kind: " + cacheKind);
        };
        Workbook workbook = new Workbook("sheet1");
        Worksheet worksheet = workbook.getCurrentWorksheet();
        worksheet.addCellFormula("1+1", "A1");
        var formula = worksheet.getCells().get("A1").getFormula();
        formula.setCachedValue(cachedValue);
        formula.setCachedValueType(Cell.CellType.DEFAULT);
        Path file = directory.resolve("formula-cache.xlsx");

        new XlsxWriter(workbook).save(file);

        try (ZipFile zip = new ZipFile(file.toFile())) {
            var entry = zip.getEntry("xl/worksheets/sheet1.xml");
            assertNotNull(entry);
            try (var input = zip.getInputStream(entry)) {
                var document = DocumentBuilderFactory.newDefaultNSInstance().newDocumentBuilder().parse(input);
                var cells = document.getElementsByTagNameNS(SPREADSHEET_NAMESPACE, "c");
                assertEquals(1, cells.getLength());
                Element cell = (Element) cells.item(0);
                assertEquals("A1", cell.getAttribute("r"));
                assertEquals(expectedXmlType, cell.hasAttribute("t") ? cell.getAttribute("t") : null);

                var formulaElement = cell.getElementsByTagNameNS(SPREADSHEET_NAMESPACE, "f").item(0);
                assertNotNull(formulaElement);
                assertEquals("1+1", formulaElement.getTextContent());
                var valueElement = cell.getElementsByTagNameNS(SPREADSHEET_NAMESPACE, "v").item(0);
                assertEquals(expectedXmlValue, valueElement == null ? null : valueElement.getTextContent());
            }
        }
    }
}
