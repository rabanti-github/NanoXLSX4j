package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.UncheckedIOException;
import java.nio.charset.StandardCharsets;
import javax.xml.stream.XMLStreamException;

import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReadProcessorHandler;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.FormulaData;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;

class FinalizingProcessorTest {
    @Test
    @DisplayName("getWorkbook returns the workbook assigned through setWorkbook")
    void workbookGetSetTest() {
        FinalizingProcessor processor = new FinalizingProcessor();
        Workbook workbook = new Workbook("sheet1");

        processor.setWorkbook(workbook);

        assertSame(workbook, processor.getWorkbook());
    }

    @Test
    @DisplayName("getOptions returns the options assigned through setOptions")
    void optionsGetSetTest() {
        FinalizingProcessor processor = new FinalizingProcessor();
        ReaderOptions options = new ReaderOptions();

        processor.setOptions(options);

        assertSame(options, processor.getOptions());
    }

    @Test
    @DisplayName("getInlinePluginHandler returns the handler assigned through setInlinePluginHandler")
    void inlinePluginHandlerGetSetTest() {
        FinalizingProcessor processor = new FinalizingProcessor();

        InlineReadProcessorHandler handler = ReaderPluginHandler::handleInlineQueueProcessorPlugins;
        processor.setInlinePluginHandler(handler);

        assertSame(handler, processor.getInlinePluginHandler());
    }

    @Test
    @DisplayName("Defined-name finalization skips plain cells and formulas without metadata")
    void retagReferenceCellsSkipsCellsWithoutFormulaMetadataTest() {
        Workbook workbook = new Workbook("sheet1");
        Worksheet worksheet = workbook.getCurrentWorksheet();
        var definedName = workbook.addDefinedNameCell("TargetName", worksheet, "A1");
        worksheet.addCell(10, "A1");
        worksheet.addCell("TargetName", "B1");
        Cell plainCell = worksheet.getCells().get("B1");
        // A custom cell can report a formula type without exposing its formula metadata.
        Cell formulaWithoutMetadata = new Cell("TargetName", Cell.CellType.FORMULA) {
            @Override
            public FormulaData getFormula() {
                return null;
            }
        };
        worksheet.addCell(formulaWithoutMetadata, "C1");
        worksheet.addCellFormula("TargetName", "D1");
        FinalizingProcessor processor = new FinalizingProcessor();
        processor.init(workbook, new ReaderOptions(), null);

        processor.execute();

        assertSame(plainCell, worksheet.getCells().get("B1"));
        assertEquals("TargetName", plainCell.getValue());
        assertSame(formulaWithoutMetadata, worksheet.getCells().get("C1"));
        assertSame(definedName, worksheet.getCells().get("D1").getFormula().getDefinedNameReference());
    }
}
