package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import static org.junit.jupiter.api.Assertions.assertDoesNotThrow;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;

import java.util.function.BiConsumer;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.exceptions.NotSupportedContentException;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.WriteContext;

class CompatibilityProcessorTest {
    @Test
    @DisplayName("Test that an external formula added through the worksheet API is rejected")
    void formulasAddedExternalLinkCompatibilityCheckFailTest() {
        Workbook workbook = new Workbook("sheet1");
        workbook.getCurrentWorksheet().addCellFormula("[1]ExternalSheet!A1", "A1");
        CompatibilityProcessor processor = createProcessor(workbook);

        assertThrows(NotSupportedContentException.class, processor::execute);
    }

    @Test
    @DisplayName("Test that an external formula in a copied worksheet is rejected")
    void formulasCopiedWorksheetExternalLinkCompatibilityCheckFailTest() {
        Workbook source = new Workbook("source");
        source.getCurrentWorksheet().addCellFormula("[1]ExternalSheet!A1", "A1");
        Workbook target = new Workbook("target");
        Workbook.copyWorksheetTo(source.getCurrentWorksheet(), "copy", target);
        CompatibilityProcessor processor = createProcessor(target);

        assertThrows(NotSupportedContentException.class, processor::execute);
    }

    @Test
    @DisplayName("Test that an external formula in a copied cell is rejected")
    void formulasCopiedCellExternalLinkCompatibilityCheckFailTest() {
        Workbook source = new Workbook("source");
        source.getCurrentWorksheet().addCellFormula("[1]ExternalSheet!A1", "A1");
        Workbook target = new Workbook("target");
        // Worksheet.copy() calls the package-private Cell.copy() in Java.
        Worksheet copiedSheet = source.getCurrentWorksheet().copy();
        Cell copiedCell = copiedSheet.getCells().get("A1");
        copiedSheet.removeCell("A1");
        target.getCurrentWorksheet().addCell(copiedCell, "B2");
        CompatibilityProcessor processor = createProcessor(target);

        assertThrows(NotSupportedContentException.class, processor::execute);
    }

    @Test
    @DisplayName("Test that an external formula stored as a raw cell value is rejected")
    void formulasRawCellExternalLinkCompatibilityCheckFailTest() {
        Workbook workbook = new Workbook("sheet1");
        Cell cell = new Cell("local value", Cell.CellType.STRING);
        workbook.getCurrentWorksheet().addCell(cell, "A1");
        cell.setDataType(Cell.CellType.FORMULA);
        cell.setValue("[1]ExternalSheet!A1");
        assertNotNull(workbook.getCurrentWorksheet().getCells().get("A1").getFormula());
        CompatibilityProcessor processor = createProcessor(workbook);

        assertThrows(NotSupportedContentException.class, processor::execute);
    }

    @Test
    @DisplayName("Test that a compatible raw formula cell passes external link validation")
    void formulasRawCellCompatibleExpressionTest() {
        Workbook workbook = new Workbook("sheet1");
        workbook.getCurrentWorksheet().addCell(new Cell("Table1[Column]", Cell.CellType.FORMULA), "A1");
        CompatibilityProcessor processor = createProcessor(workbook);

        processor.execute();

        assertFalse(workbook.getFeatures().containsExternalLink());
    }

    @Test
    @DisplayName("Test that an external formula stored as a raw non-string value is rejected")
    void formulasRawObjectExternalLinkCompatibilityCheckFailTest() {
        Workbook workbook = new Workbook("sheet1");
        workbook.getCurrentWorksheet().addCell(
                new Cell(new StringBuilder("[1]ExternalSheet!A1"), Cell.CellType.FORMULA), "A1");
        CompatibilityProcessor processor = createProcessor(workbook);

        assertThrows(NotSupportedContentException.class, processor::execute);
    }

    @Test
    @DisplayName("Test that a null raw formula value passes validation without processing data")
    void formulasRawNullCompatibleExpressionTest() {
        Workbook workbook = new Workbook("sheet1");
        workbook.getCurrentWorksheet().addCell(new Cell(null, Cell.CellType.FORMULA), "A1");
        CompatibilityProcessor processor = createProcessor(workbook);

        assertDoesNotThrow(processor::execute);
    }

    @ParameterizedTest
    @DisplayName("Test that compatible formula expressions pass external link validation")
    @ValueSource(
            strings = {
                    "SUM(A1:A2)",
                    "Table1[Column]",
                    "Table1[1]",
                    "R[1]C[1]",
                    "INDIRECT(\"[1]Sheet1!A1\")"}
    )
    void formulasCompatibleExpressionTest(String expression) {
        Workbook workbook = new Workbook("sheet1");
        workbook.getCurrentWorksheet().addCellFormula(expression, "A1");
        CompatibilityProcessor processor = createProcessor(workbook);

        processor.execute();

        assertFalse(workbook.getFeatures().containsExternalLink());
    }

    @Test
    @DisplayName("getWriteContext returns the context assigned through setWriteContext")
    void writeContextGetSetTest() {
        CompatibilityProcessor processor = new CompatibilityProcessor();
        WriteContext context = new XlsxWriter(new Workbook("sheet1"));

        processor.setWriteContext(context);

        assertSame(context, processor.getWriteContext());
    }

    @Test
    @DisplayName("getInlinePluginHandler returns the handler assigned through setInlinePluginHandler")
    void inlinePluginHandlerGetSetTest() {
        CompatibilityProcessor processor = new CompatibilityProcessor();
        BiConsumer<WriteContext, String> handler = WriterPluginHandler::handleInlineQueueProcessorPlugins;

        processor.setInlinePluginHandler(handler);

        assertSame(handler, processor.getInlinePluginHandler());
    }

    private static CompatibilityProcessor createProcessor(Workbook workbook) {
        CompatibilityProcessor processor = new CompatibilityProcessor();
        processor.init(new XlsxWriter(workbook), null);
        return processor;
    }
}
