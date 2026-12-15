package ch.rabanti.nanoxlsx4j.roundtrip.reader;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.time.Duration;
import java.util.Calendar;
import java.util.TimeZone;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;
import javax.xml.parsers.DocumentBuilderFactory;
import javax.xml.parsers.ParserConfigurationException;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.w3c.dom.Element;
import org.xml.sax.SAXException;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.DefinedName;
import ch.rabanti.nanoxlsx4j.FormulaData;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.enums.FormulaError;
import ch.rabanti.nanoxlsx4j.reader.WorkbookReader;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.writer.WorkbookWriter;

class FormulaCachedValueTest {
    private static final String SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    @Test
    @DisplayName("Test of writing and reading a formula without a cached value")
    void formulaWithoutCachedValueWriteReadTest() throws Exception {
        Workbook workbook = createWorkbook();
        workbook.getCurrentWorksheet().addCellFormula("1+1", "A1");

        byte[] bytes = saveWorkbook(workbook);
        Element cellElement = readCellElement(bytes, "A1");
        assertNull(cellElement.getAttributeNode("t"));
        assertNotNull(cellElement.getElementsByTagNameNS(SPREADSHEET_NS, "f").item(0));
        assertNull(cellElement.getElementsByTagNameNS(SPREADSHEET_NS, "v").item(0));

        Cell cell = WorkbookReader.load(new ByteArrayInputStream(bytes)).getCurrentWorksheet().getCells().get("A1");
        assertEquals(Cell.CellType.FORMULA, cell.getDataType());
        assertEquals("1+1", cell.getValue());
        assertEquals("1+1", cell.getFormula().getExpression());
        assertNull(cell.getFormula().getCachedValue());
        assertEquals(Cell.CellType.DEFAULT, cell.getFormula().getCachedValueType());
    }

    @ParameterizedTest
    @DisplayName("Test of writing API-created formula cached value types")
    @CsvSource(
            {
                    "0, STRING, str, 0",
                    "2, NUMBER, , 2",
                    "true, BOOL, b, 1"
            }
    )
    void formulaCachedValueWriteTest(
            String rawCachedValue, Cell.CellType expectedCachedValueType, String expectedXmlType,
            String expectedValue
    ) throws Exception {
        Object cachedValue = switch (expectedCachedValueType) {
            case STRING -> rawCachedValue;
            case NUMBER -> Integer.valueOf(rawCachedValue);
            case BOOL -> Boolean.valueOf(rawCachedValue);
            default -> throw new IllegalArgumentException("Unsupported cached value type: " + expectedCachedValueType);
        };
        Workbook workbook = createWorkbookWithCachedFormula(cachedValue);
        byte[] archive = saveWorkbook(workbook);
        assertCellXml(archive, "A1", expectedXmlType, expectedValue);
        assertEquals(
                expectedCachedValueType,
                workbook.getCurrentWorksheet().getCells().get("A1").getFormula().getCachedValueType()
        );
        FormulaData reloadedFormula = WorkbookReader.load(new ByteArrayInputStream(archive)).getCurrentWorksheet()
                .getCells().get("A1").getFormula();
        assertEquals(expectedValue, reloadedFormula.getCachedValue());
        assertEquals(expectedCachedValueType, reloadedFormula.getCachedValueType());
    }

    @Test
    @DisplayName("Test of writing special API-created formula cached value types")
    void formulaCachedValueWriteTest2() throws Exception {
        Calendar calendar = Calendar.getInstance(TimeZone.getTimeZone("UTC"));
        calendar.clear();
        calendar.set(2026, Calendar.JULY, 30);
        Workbook workbook = createWorkbook();
        addFormulaWithCache(workbook, "A1", calendar.getTime());
        addFormulaWithCache(workbook, "B1", Duration.ofHours(12));
        addFormulaWithCache(workbook, "C1", FormulaError.DIVISION_BY_ZERO);

        byte[] bytes = saveWorkbook(workbook);
        assertCellXml(bytes, "A1", null, "46233");
        assertCellXml(bytes, "B1", null, "0.5");
        assertCellXml(bytes, "C1", "e", "#DIV/0!");
    }

    @ParameterizedTest
    @DisplayName("Test of distinguishing numeric and ISO date formula caches")
    @CsvSource(
            value = {
                    "46233.5, NULL",
                    "'1,234', d",
                    "123-, d",
                    "2026-07-30T00:00:00Z, d"},
            nullValues = "NULL"
    )
    void formulaCachedDateValueWriteTest(String cachedValue, String expectedXmlType) throws Exception {
        Workbook workbook = createWorkbookWithCachedFormula(cachedValue);
        workbook.getCurrentWorksheet().getCells().get("A1").getFormula().setCachedValueType(Cell.CellType.DATE);
        assertCellXml(saveWorkbook(workbook), "A1", expectedXmlType, cachedValue);
    }

    @ParameterizedTest
    @DisplayName("Test of reading formula cached value types")
    @CsvSource(
            value = {
                    "A1, NUMBER, 2",
                    "B1, NUMBER, 3",
                    "C1, STRING, 0",
                    "D1, BOOL, 1",
                    "E1, ERROR, DIVISION_BY_ZERO",
                    "F1, DATE, 2026-07-30T00:00:00Z",
                    "G1, STRING, shared",
                    "H1, STRING, inline",
                    "I1, DEFAULT, unsupported",
                    "J1, DEFAULT, NULL"},
            nullValues = "NULL"
    )
    void formulaCachedValueReadTest(String address, Cell.CellType expectedType, String expectedValue)
            throws IOException {
        Cell cell = WorkbookReader.load(createStandardsFormulaWorkbook(false)).getCurrentWorksheet().getCells()
                .get(address);
        assertEquals(Cell.CellType.FORMULA, cell.getDataType());
        assertEquals("1+1", cell.getValue());
        assertEquals("1+1", cell.getFormula().getExpression());
        Object value = expectedType == Cell.CellType.ERROR ? FormulaError.valueOf(expectedValue) : expectedValue;
        assertEquals(value, cell.getFormula().getCachedValue());
        assertEquals(expectedType, cell.getFormula().getCachedValueType());
    }

    @Test
    @DisplayName("Test of distinguishing standalone errors from formula error results when reading")
    void errorCellAndFormulaReadTest() throws IOException {
        Workbook workbook = WorkbookReader.load(createStandardsFormulaWorkbook(true));
        var cells = workbook.getCurrentWorksheet().getCells();
        Cell formulaCell = cells.get("E1");
        Cell errorCell = cells.get("K1");
        Cell unknownErrorCell = cells.get("L1");

        assertEquals(Cell.CellType.FORMULA, formulaCell.getDataType());
        assertEquals("[1]ExternalSheet!A1", formulaCell.getValue());
        assertEquals("[1]ExternalSheet!A1", formulaCell.getFormula().getExpression());
        assertEquals(FormulaError.DIVISION_BY_ZERO, formulaCell.getFormula().getCachedValue());
        assertEquals(Cell.CellType.ERROR, formulaCell.getFormula().getCachedValueType());
        assertTrue(formulaCell.getFormula().hasExternalReferences());
        assertEquals(Cell.CellType.ERROR, errorCell.getDataType());
        assertEquals(FormulaError.REFERENCE, errorCell.getValue());
        assertNull(errorCell.getFormula());
        assertEquals(Cell.CellType.ERROR, unknownErrorCell.getDataType());
        assertEquals(FormulaError.UNKNOWN_ERROR, unknownErrorCell.getValue());
        assertNull(unknownErrorCell.getFormula());
        assertEquals(10, cells.values().stream().filter(cell -> cell.getDataType() == Cell.CellType.FORMULA).count());
    }

    @Test
    @DisplayName("Test of normalizing formula cached value types after reading and writing")
    void formulaCachedValueWriteReadTest() throws Exception {
        Workbook workbook = WorkbookReader.load(createStandardsFormulaWorkbook(false));
        byte[] result = saveWorkbook(workbook);
        assertCellXml(result, "A1", null, "2");
        assertCellXml(result, "B1", null, "3");
        assertCellXml(result, "C1", "str", "0");
        assertCellXml(result, "D1", "b", "1");
        assertCellXml(result, "E1", "e", "#DIV/0!");
        assertCellXml(result, "F1", "d", "2026-07-30T00:00:00Z");
        assertCellXml(result, "G1", "str", "shared");
        assertCellXml(result, "H1", "str", "inline");
        assertCellXml(result, "I1", "str", "unsupported");
        Element noCache = readCellElement(result, "J1");
        assertNull(noCache.getAttributeNode("t"));
        assertNull(noCache.getElementsByTagNameNS(SPREADSHEET_NS, "v").item(0));
    }

    @ParameterizedTest
    @DisplayName("Test of writing a numeric zero cache for empty defined-name references")
    @CsvSource(
            value = {
                    "NULL",
                    "''"},
            nullValues = "NULL"
    )
    void emptyDefinedNameReferenceWriteTest(String cachedValue) throws Exception {
        Workbook workbook = createWorkbook();
        DefinedName name = workbook.addDefinedNameFormula("emptyRef", "B1");
        workbook.getCurrentWorksheet().addCellReference(name, "A1", cachedValue);
        assertCellXml(saveWorkbook(workbook), "A1", null, "0");
        assertEquals(
                Cell.CellType.NUMBER,
                workbook.getCurrentWorksheet().getCells().get("A1").getFormula().getCachedValueType()
        );
    }

    @Test
    @DisplayName("Test of writing a boolean constant defined-name cache")
    void booleanDefinedNameReferenceWriteTest() throws Exception {
        Workbook workbook = createWorkbook();
        DefinedName name = workbook.addDefinedNameConstant("boolRef", true);
        workbook.getCurrentWorksheet().addCellReference(name, "A1");
        byte[] archive = saveWorkbook(workbook);
        assertCellXml(archive, "A1", "b", "1");
        assertEquals(
                Cell.CellType.BOOL,
                workbook.getCurrentWorksheet().getCells().get("A1").getFormula().getCachedValueType()
        );

        Workbook loaded = WorkbookReader.load(new ByteArrayInputStream(archive));
        FormulaData formula = loaded.getCurrentWorksheet().getCells().get("A1").getFormula();
        assertSame(loaded.getDefinedName("boolRef", null), formula.getDefinedNameReference());
        assertEquals(Cell.CellType.BOOL, formula.getCachedValueType());
        assertEquals("1", formula.getCachedValue());
    }

    @Test
    @DisplayName("Test of propagating a defined-name formula error to the referencing cell")
    void definedNameFormulaErrorWriteTest() throws Exception {
        Workbook workbook = createWorkbook();
        DefinedName name = DefinedName.resolveDefinedName("errorRef", "#REF!", workbook, null, null);
        workbook.addDefinedName(name);
        workbook.getCurrentWorksheet().addCellReference(name, "A1");
        byte[] archive = saveWorkbook(workbook);
        assertCellXml(archive, "A1", "e", "0");
        assertEquals(
                "errorRef",
                readCellElement(archive, "A1").getElementsByTagNameNS(SPREADSHEET_NS, "f").item(0).getTextContent()
        );
    }

    private static Workbook createWorkbook() {
        return new Workbook("sheet1");
    }

    private static Workbook createWorkbookWithCachedFormula(Object cachedValue) {
        Workbook workbook = createWorkbook();
        addFormulaWithCache(workbook, "A1", cachedValue);
        return workbook;
    }

    private static void addFormulaWithCache(Workbook workbook, String address, Object cachedValue) {
        workbook.getCurrentWorksheet().addCellFormula("1+1", address);
        FormulaData expected = new FormulaData("1+1", cachedValue);
        FormulaData formula = workbook.getCurrentWorksheet().getCells().get(address).getFormula();
        formula.setCachedValue(expected.getCachedValue());
        formula.setCachedValueType(expected.getCachedValueType());
    }

    private static byte[] saveWorkbook(Workbook workbook) throws IOException {
        ByteArrayOutputStream stream = new ByteArrayOutputStream();
        WorkbookWriter.saveAsStream(workbook, stream, true);
        return stream.toByteArray();
    }

    private static ByteArrayInputStream createStandardsFormulaWorkbook(boolean useExternalErrorFormula)
            throws IOException {
        Workbook workbook = createWorkbook();
        workbook.getCurrentWorksheet().addCell("shared", "A1");
        String errorFormula = useExternalErrorFormula ? "[1]ExternalSheet!A1" : "1+1";
        String worksheetXml = """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <worksheet xmlns="%s"><sheetData><row r="1">
                <c r="A1"><f>1+1</f><v>2</v></c>
                <c r="B1" t="n"><f>1+1</f><v>3</v></c>
                <c r="C1" t="str"><f>1+1</f><v>0</v></c>
                <c r="D1" t="b"><f>1+1</f><v>1</v></c>
                <c r="E1" t="e"><f>%s</f><v>#DIV/0!</v></c>
                <c r="F1" t="d"><f>1+1</f><v>2026-07-30T00:00:00Z</v></c>
                <c r="G1" t="s"><f>1+1</f><v>0</v></c>
                <c r="H1" t="inlineStr"><f>1+1</f><is><t>inline</t></is></c>
                <c r="I1" t="unsupported"><f>1+1</f><v>unsupported</v></c>
                <c r="J1" t="str"><f>1+1</f></c>
                <c r="K1" t="e"><v>#REF!</v></c>
                <c r="L1" t="e"><v>#UNKNOWN!</v></c>
                </row></sheetData></worksheet>
                """.formatted(SPREADSHEET_NS, errorFormula);
        ByteArrayOutputStream target = new ByteArrayOutputStream();
        try (
                ZipInputStream source = new ZipInputStream(
                        new ByteArrayInputStream(saveWorkbook(workbook))); ZipOutputStream result = new ZipOutputStream(
                target)
        ) {
            for (ZipEntry entry; (entry = source.getNextEntry()) != null; ) {
                result.putNextEntry(new ZipEntry(entry.getName()));
                if ("xl/worksheets/sheet1.xml".equals(entry.getName())) {
                    result.write(worksheetXml.getBytes(StandardCharsets.UTF_8));
                } else {
                    source.transferTo(result);
                }
                result.closeEntry();
            }
        }
        return new ByteArrayInputStream(target.toByteArray());
    }

    private static void assertCellXml(byte[] bytes, String address, String xmlType, String value)
            throws IOException, ParserConfigurationException, SAXException {
        Element cell = readCellElement(bytes, address);
        assertEquals(xmlType, cell.hasAttribute("t") ? cell.getAttribute("t") : null);
        var cached = cell.getElementsByTagNameNS(SPREADSHEET_NS, "v").item(0);
        assertNotNull(cached);
        assertEquals(value, cached.getTextContent());
    }

    private static Element readCellElement(byte[] bytes, String address)
            throws IOException, ParserConfigurationException, SAXException {
        String xml = TestUtils.readZipEntry(bytes, "xl/worksheets/sheet1.xml");
        DocumentBuilderFactory factory = DocumentBuilderFactory.newNSInstance();
        var document = factory.newDocumentBuilder()
                .parse(new ByteArrayInputStream(xml.getBytes(StandardCharsets.UTF_8)));
        var cells = document.getElementsByTagNameNS(SPREADSHEET_NS, "c");
        for (int i = 0; i < cells.getLength(); i++) {
            Element cell = (Element) cells.item(i);
            if (address.equals(cell.getAttribute("r"))) {
                return cell;
            }
        }
        throw new IOException("Missing cell " + address);
    }
}
