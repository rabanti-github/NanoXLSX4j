package ch.rabanti.nanoxlsx4j.roundtrip.workbooks;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.time.Duration;
import java.time.Instant;
import java.util.Date;
import java.util.List;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.NullSource;
import org.junit.jupiter.params.provider.ValueSource;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.DefinedName;
import ch.rabanti.nanoxlsx4j.FormulaData;
import ch.rabanti.nanoxlsx4j.LegacyPassword;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.colors.Color;
import ch.rabanti.nanoxlsx4j.colors.IndexedColor;
import ch.rabanti.nanoxlsx4j.exceptions.NotSupportedContentException;
import ch.rabanti.nanoxlsx4j.reader.WorkbookReader;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.styles.BasicStyles;
import ch.rabanti.nanoxlsx4j.styles.Fill;
import ch.rabanti.nanoxlsx4j.writer.WorkbookWriter;

class WorkbookWriteReadTest {
    @Test
    @DisplayName("Test of the correct processing of 3 strings when saving and loading a workbook")
    void stringProcessingTest() throws IOException {
        Workbook workbook = new Workbook("sheet1");
        Worksheet worksheet = workbook.getCurrentWorksheet();
        worksheet.addCell("Text1", "A1");
        worksheet.addCell("Text2", "A2");
        worksheet.addCell("", "A3");
        worksheet.addCell(null, "A4");
        worksheet.addCell("Text1", "A5");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        Worksheet given = givenWorkbook.getCurrentWorksheet();
        assertEquals(Cell.CellType.STRING, given.getCells().get("A1").getDataType());
        assertEquals("Text1", given.getCells().get("A1").getValue());
        assertEquals(Cell.CellType.STRING, given.getCells().get("A2").getDataType());
        assertEquals("Text2", given.getCells().get("A2").getValue());
        assertEquals(Cell.CellType.STRING, given.getCells().get("A3").getDataType());
        assertEquals("", given.getCells().get("A3").getValue());
        assertEquals(Cell.CellType.EMPTY, given.getCells().get("A4").getDataType());
        assertNull(given.getCells().get("A4").getValue());
        assertEquals(Cell.CellType.STRING, given.getCells().get("A5").getDataType());
        assertEquals("Text1", given.getCells().get("A5").getValue());
    }

    @Test
    @DisplayName("Test of the most recently used ARGB colors when writing and reading a workbook")
    void readMruColorsTest() throws IOException {
        Workbook workbook = new Workbook();
        String color1 = "AACC00";
        String color2 = "FFDD22";
        workbook.addMruColor(color1);
        workbook.addMruColor(color2);

        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        List<Color> mruColors = givenWorkbook.getMruColors().stream().sorted().toList();
        assertEquals(2, mruColors.size());
        assertEquals("FF" + color1, mruColors.get(0).getArgbValue());
        assertEquals("FF" + color2, mruColors.get(1).getArgbValue());
    }

    @Test
    @DisplayName("Test of the most recently used indexed colors when writing and reading a workbook")
    void readMruColorsTest2() throws IOException {
        Workbook workbook = new Workbook();
        workbook.addMruColor(Color.createIndexed(IndexedColor.Value.BLUE_4));
        workbook.addMruColor(Color.createIndexed(IndexedColor.Value.STRONG_YELLOW));

        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        List<Color> mruColors = givenWorkbook.getMruColors().stream().sorted().toList();
        assertEquals(2, mruColors.size());
        assertEquals(IndexedColor.getArgbValue(IndexedColor.Value.BLUE_4), mruColors.get(0).getArgbValue());
        assertEquals(IndexedColor.getArgbValue(IndexedColor.Value.STRONG_YELLOW), mruColors.get(1).getArgbValue());
    }

    @Test
    @DisplayName(
            "Test of the most recently used colors when writing and reading a workbook, omitting the default " +
                    "color"
    )
    void readMruColorsTest3() throws IOException {
        Workbook workbook = new Workbook();
        String color1 = "AACC00";
        String color2 = Fill.DEFAULT_COLOR.getRgbColor()
                .getColorValue();  // Should not be added (black / default color)
        workbook.addMruColor(color1);
        workbook.addMruColor(color2);

        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        List<Color> mruColors = givenWorkbook.getMruColors();
        assertEquals(1, mruColors.size());
        assertEquals("FF" + color1, mruColors.getFirst().getArgbValue());
    }

    @Test
    @DisplayName(
            "Test of the most recently used colors when writing and reading a workbook, omitting an undefined " +
                    "color"
    )
    void readMruColorsTest4() throws IOException {
        Workbook workbook = new Workbook();
        workbook.addMruColor(Color.createNone());

        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertTrue(givenWorkbook.getMruColors().isEmpty());
    }

    @ParameterizedTest
    @ValueSource(
            booleans = {
                    true,
                    false}
    )
    @DisplayName("Test of the 'isHidden' and 'setHidden' functions when writing and reading a workbook")
    void readWorkbookHiddenTest(boolean hidden) throws IOException {
        Workbook workbook = new Workbook();
        workbook.setHidden(hidden);
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(hidden, givenWorkbook.isHidden());
    }

    @ParameterizedTest
    @ValueSource(
            ints = {
                    0,
                    1,
                    2}
    )
    @DisplayName("Test of the selected worksheet when writing and reading a workbook")
    void readWorkbookSelectedWorksheetTest(int index) throws IOException {
        Workbook workbook = new Workbook("sheet1");
        workbook.addWorksheet("sheet2");
        workbook.addWorksheet("sheet3");
        workbook.addWorksheet("sheet4");
        workbook.setSelectedWorksheet(index);
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(index, givenWorkbook.getSelectedWorksheet());
    }

    @ParameterizedTest
    @ValueSource(
            booleans = {
                    true,
                    false}
    )
    @DisplayName("Test of the lock windows property when writing and reading a workbook")
    void readWorkbookLockWindowsTest(boolean locked) throws IOException {
        Workbook workbook = new Workbook("sheet1");
        workbook.setWorkbookProtection(true, locked, false, null);
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(locked, givenWorkbook.isLockWindowsIfProtected());
    }

    @ParameterizedTest
    @ValueSource(
            booleans = {
                    true,
                    false}
    )
    @DisplayName("Test of the lock structure property when writing and reading a workbook")
    void readWorkbookLockStructureTest(boolean locked) throws IOException {
        Workbook workbook = new Workbook("sheet1");
        workbook.setWorkbookProtection(true, false, locked, null);
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(locked, givenWorkbook.isLockStructureIfProtected());
    }

    @Test
    @DisplayName("Test that a workbook without defined names produces no defined names after round-trip")
    void definedNamesEmptyRoundTrip() throws IOException {
        Workbook workbook = new Workbook("sheet1");
        workbook.getCurrentWorksheet().addCell(1, "A1");
        Workbook given = TestUtils.writeAndReadWorkbook(workbook);
        assertTrue(given.getDefinedNames().isEmpty());
    }

    @Test
    @DisplayName("Test of a workbook-scoped defined name with a single cell reference")
    void definedNamesWorkbookScopeCellReference() throws IOException {
        Workbook workbook = new Workbook("sheet1");
        workbook.getCurrentWorksheet().addCell(42, "A1");
        workbook.addDefinedNameCell("MyCell", workbook.getCurrentWorksheet(), "A1");
        Workbook given = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(1, given.getDefinedNames().size());
        DefinedName name = given.getDefinedName("MyCell", null);
        assertEquals(DefinedName.NameType.CELL, name.getType());
        assertEquals("$A$1", name.getTextValue());
        assertSame(given.getCurrentWorksheet(), name.getTargetWorksheet());
        assertNull(name.getLocalSheet());
        assertNull(name.getComment());
    }

    @Test
    @DisplayName("Test of a workbook-scoped defined name with a range reference")
    void definedNamesWorkbookScopeRangeReference() throws IOException {
        Workbook workbook = new Workbook("sheet1");
        workbook.addDefinedNameRange("MyRange", workbook.getCurrentWorksheet(), "A1:B3");
        Workbook given = TestUtils.writeAndReadWorkbook(workbook);
        DefinedName name = given.getDefinedName("MyRange", null);
        assertEquals(DefinedName.NameType.RANGE, name.getType());
        assertEquals("$A$1:$B$3", name.getTextValue());
        assertSame(given.getCurrentWorksheet(), name.getTargetWorksheet());
    }

    @Test
    @DisplayName("Test of a workbook-scoped defined name holding a formula expression")
    void definedNamesWorkbookScopeFormulaReference() throws IOException {
        Workbook workbook = new Workbook("sheet1");
        workbook.addDefinedNameFormula("MySum", "SUM(sheet1!$A$1:$A$3)");
        Workbook given = TestUtils.writeAndReadWorkbook(workbook);
        DefinedName name = given.getDefinedName("MySum", null);
        assertNotNull(name);
        assertEquals("SUM(sheet1!$A$1:$A$3)", name.getTextValue());
    }

    @Test
    @DisplayName("Test of a worksheet-scoped defined name (localSheetId) round-trip")
    void definedNamesWorksheetScope() throws IOException {
        Workbook workbook = new Workbook("sheet1");
        workbook.addWorksheet("sheet2");
        workbook.addDefinedNameCell("LocalName", workbook.getWorksheet(1), "B2", workbook.getWorksheet(1));
        Workbook given = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(1, given.getDefinedNames().size());
        Worksheet sheet2 = given.getWorksheet("sheet2");
        DefinedName name = given.getDefinedName("LocalName", sheet2);
        assertNotNull(name);
        assertEquals("$B$2", name.getTextValue());
        assertSame(sheet2, name.getLocalSheet());
    }

    @Test
    @DisplayName("Test of multiple defined names preserving insertion order on round-trip")
    void definedNamesOrderPreserved() throws IOException {
        Workbook workbook = new Workbook("sheet1");
        workbook.addDefinedNameCell("Beta", workbook.getCurrentWorksheet(), "A1");
        workbook.addDefinedNameCell("Alpha", workbook.getCurrentWorksheet(), "A2");
        workbook.addDefinedNameCell("Gamma", workbook.getCurrentWorksheet(), "A3");
        Workbook given = TestUtils.writeAndReadWorkbook(workbook);
        List<DefinedName> names = given.getDefinedNames();
        assertEquals(3, names.size());
        assertEquals("Beta", names.get(0).getName());
        assertEquals("Alpha", names.get(1).getName());
        assertEquals("Gamma", names.get(2).getName());
    }

    @Test
    @DisplayName("Test of the comment attribute round-trip on a defined name")
    void definedNamesCommentRoundTrip() throws IOException {
        Workbook workbook = new Workbook("sheet1");
        workbook.addDefinedNameCell("MyName", workbook.getCurrentWorksheet(), "A1", null, "this is a comment");
        Workbook given = TestUtils.writeAndReadWorkbook(workbook);
        DefinedName name = given.getDefinedName("MyName", null);
        assertNotNull(name);
        assertEquals("this is a comment", name.getComment());
    }

    @ParameterizedTest
    @DisplayName("Test of defined name constant round trips")
    @CsvSource(
            {
                    "STRING, A \"quoted\" value",
                    "STRING, '   '",
                    "BOOL, true",
                    "INT, -42",
                    "DOUBLE, 2.5"
            }
    )
    void definedNamesConstantRoundTrip(String type, String rawValue) throws IOException {
        Object value = switch (type) {
            case "STRING" -> rawValue;
            case "BOOL" -> Boolean.valueOf(rawValue);
            case "INT" -> Integer.valueOf(rawValue);
            case "DOUBLE" -> Double.valueOf(rawValue);
            default -> throw new IllegalArgumentException(type);
        };
        Workbook workbook = new Workbook("sheet1");
        workbook.addDefinedNameConstant("ConstantName", value);
        DefinedName given = TestUtils.writeAndReadWorkbook(workbook).getDefinedName("constantname", null);
        assertEquals(DefinedName.NameType.CONSTANT, given.getType());
        assertEquals(value, given.getValue());
    }

    @Test
    @DisplayName("Test of date and time defined name constant round trips")
    void definedNamesDateTimeConstantRoundTrip() throws IOException {
        Workbook workbook = new Workbook("sheet1");
        workbook.addDefinedNameConstant("DateName", Date.from(Instant.parse("2026-07-31T12:00:00Z")));
        workbook.addDefinedNameConstant("TimeName", Duration.ofHours(6));

        Workbook given = TestUtils.writeAndReadWorkbook(workbook);
        assertInstanceOf(Double.class, given.getDefinedName("DateName", null).getValue());
        assertInstanceOf(Double.class, given.getDefinedName("TimeName", null).getValue());
    }

    @Test
    @DisplayName("Test of scoped formula reference resolution after round-trip")
    void definedNamesScopedFormulaReferencesRoundTrip() throws IOException {
        Workbook workbook = new Workbook("sheet1");
        Worksheet sheet1 = workbook.getCurrentWorksheet();
        workbook.addWorksheet("sheet2");
        Worksheet sheet2 = workbook.getCurrentWorksheet();
        DefinedName global = workbook.addDefinedNameConstant("Rate", 1);
        DefinedName local = workbook.addDefinedNameConstant("RATE", 2, sheet1);
        sheet1.addCellReference(local, "A1", BasicStyles.getBold().copyStyle(), 2);
        sheet2.addCellReference(global, "A1", 1);

        Workbook given = TestUtils.writeAndReadWorkbook(workbook);
        Cell first = given.getWorksheet(0).getCells().get("A1");
        Cell second = given.getWorksheet(1).getCells().get("A1");
        assertSame(given.getDefinedName("rate", given.getWorksheet(0)), first.getFormula().getDefinedNameReference());
        assertSame(given.getDefinedName("RATE", null), second.getFormula().getDefinedNameReference());
        assertNotNull(first.getCellStyle());
        assertEquals(Cell.CellType.NUMBER, first.getFormula().getCachedValueType());
        assertEquals("2", first.getFormula().getCachedValue());
    }

    @Test
    @DisplayName("Test of range formula reference reconstruction after round-trip")
    void definedNamesRangeFormulaRoundTrip() throws IOException {
        Workbook workbook = new Workbook("sheet1");
        DefinedName range = workbook.addDefinedNameRange("RangeName", workbook.getCurrentWorksheet(), "A1:B2");
        workbook.getCurrentWorksheet().addCellReference(range, "D4", 12);

        Workbook given = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(4, given.getCurrentWorksheet().getCells().size());
        Cell master = given.getCurrentWorksheet().getCells().get("D4");
        assertSame(given.getDefinedName("rangename", null), master.getFormula().getDefinedNameReference());
        assertEquals("D4:E5", master.getFormula().getFormulaRange());
        assertEquals("12", master.getFormula().getCachedValue());
        assertEquals("D4", given.getCurrentWorksheet().getCells().get("E5").getFormula().getMasterCellAddress());
    }

    @Test
    @DisplayName("Test of generated defined name workbook XML")
    void definedNamesWorkbookXmlTest() throws IOException {
        Workbook workbook = new Workbook("Owner's Sheet");
        Worksheet worksheet = workbook.getCurrentWorksheet();
        workbook.addDefinedNameCell("CellName", worksheet, "A1", worksheet, "a & b");
        workbook.addDefinedNameConstant("StringName", "A \"quote\"");
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        WorkbookWriter.saveAsStream(workbook, output, true);
        String xml = TestUtils.readZipEntry(output.toByteArray(), "xl/workbook.xml");
        assertTrue(xml.contains("'Owner''s Sheet'!$A$1"));
        assertTrue(xml.contains("localSheetId=\"0\""));
        assertTrue(xml.contains("comment=\"a &amp; b\""));
        assertTrue(xml.contains("\"A \"\"quote\"\"\""));
    }

    @Test
    @DisplayName("Test that the compatibility check rejects a read workbook with an external defined-name link")
    void definedNamesExternalLinkCompatibilityCheckFailTest() throws IOException {
        // Hypothetical scenario (should normally not be performed manually)
        Workbook workbook = loadExternalLinkWorkbook();
        DefinedName definedName = workbook.getDefinedName("externalDefinedName", null);
        assertNotNull(definedName);
        assertTrue(definedName.hasExternalReferences(), definedName.getTextValue());
        workbook.getWorksheet("DirectLink").addCell("local value", "A1");

        assertExternalLinkSaveRejected(workbook);
    }

    @Test
    @DisplayName("Test that saving a read workbook with an external defined-name link fails")
    void definedNamesExternalLinkWriteFailTest() throws IOException {
        Workbook workbook = loadExternalLinkWorkbook();
        workbook.getWorksheet("DirectLink").addCell("local value", "A1");

        assertExternalLinkSaveRejected(workbook);
    }

    @ParameterizedTest
    @DisplayName("Test that saving a newly added external defined-name formula fails")
    @ValueSource(
            strings = {
                    "SUM('C:\\temp\\[book one.xlsx]Sheet 1'!$A$1,'..\\[other.xlsx]Data'!$B$2)",
                    "[1]ExternalSheet!$A$1"
            }
    )
    void definedNamesAddedExternalLinkWriteFailTest(String expression) {
        Workbook workbook = new Workbook("sheet1");
        DefinedName definedName = workbook.addDefinedNameFormula("ExternalFormula", expression);
        assertTrue(definedName.hasExternalReferences());

        assertExternalLinkSaveRejected(workbook);
    }

    @Test
    @DisplayName("Test that the compatibility check rejects an imported external cell formula")
    void formulasImportedExternalLinkCompatibilityCheckFailTest() throws IOException {
        Workbook workbook = loadExternalLinkWorkbook();
        workbook.removeDefinedName("externalDefinedName");
        FormulaData formula = workbook.getWorksheet("DirectLink").getCells().get("A1").getFormula();
        assertNotNull(formula);
        assertTrue(formula.hasExternalReferences());

        assertExternalLinkSaveRejected(workbook);
    }

    @Test
    @DisplayName("Test that saving an imported external cell formula fails")
    void formulasImportedExternalLinkWriteFailTest() throws IOException {
        Workbook workbook = loadExternalLinkWorkbook();
        workbook.removeDefinedName("externalDefinedName");

        assertExternalLinkSaveRejected(workbook);
    }

    @ParameterizedTest
    @DisplayName("Test that clearing an imported external cell formula permits saving")
    @ValueSource(
            booleans = {
                    true,
                    false}
    )
    void formulasImportedExternalLinkClearedTest(boolean removeCell) throws IOException {
        Workbook workbook = loadExternalLinkWorkbook();
        workbook.removeDefinedName("externalDefinedName");
        Worksheet worksheet = workbook.getWorksheet("DirectLink");
        if (removeCell) {
            worksheet.removeCell("A1");
        } else {
            worksheet.addCell("local value", "A1");
        }

        ByteArrayOutputStream output = new ByteArrayOutputStream();
        WorkbookWriter.saveAsStream(workbook, output, true);
        assertTrue(output.size() > 0);
    }

    @ParameterizedTest
    @DisplayName(
            "Test of the workbook protection password hash when writing and reading a workbook, using legacy " +
                    "password"
    )
    @NullSource
    @ValueSource(
            strings = {
                    "",
                    "A",
                    "123",
                    "test"}
    )
    void readWorkbookPasswordHashTest(String plainText) throws IOException {
        Workbook workbook = new Workbook("sheet1");
        workbook.setWorkbookProtection(true, false, true, plainText);
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        String hash = LegacyPassword.generateLegacyPasswordHash(plainText);
        if (hash.isEmpty()) {
            hash = null;
        }
        assertEquals(hash, givenWorkbook.getWorkbookProtectionPassword().getPasswordHash());
    }

    private static Workbook loadExternalLinkWorkbook() throws IOException {
        try (InputStream input = WorkbookWriteReadTest.class.getResourceAsStream("/xlsx/external_link.xlsx")) {
            assertNotNull(input);
            return WorkbookReader.load(input);
        }
    }

    private static void assertExternalLinkSaveRejected(Workbook workbook) {
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        IOException exception = assertThrows(
                IOException.class, () -> WorkbookWriter.saveAsStream(workbook, output, true));
        assertInstanceOf(NotSupportedContentException.class, exception.getCause());
    }
}
