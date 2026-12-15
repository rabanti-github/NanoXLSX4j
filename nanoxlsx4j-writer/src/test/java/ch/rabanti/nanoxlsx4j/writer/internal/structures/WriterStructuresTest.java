package ch.rabanti.nanoxlsx4j.writer.internal.structures;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertSame;

import java.util.List;
import java.util.stream.StreamSupport;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.styles.StyleManager;
import ch.rabanti.nanoxlsx4j.styles.StyleRepository;
import ch.rabanti.nanoxlsx4j.writer.internal.structures.PackagePartDefinition.PackagePartType;

class WriterStructuresTest {
    @ParameterizedTest
    @DisplayName("Document paths normalize slash and backslash separators and reflect path and filename changes")
    @ValueSource(
            strings = {
                    "xl/worksheets/",
                    "xl/worksheets",
                    "xl\\worksheets\\",
                    "xl\\worksheets"}
    )
    void documentPathSeparatorsTest(String path) {
        DocumentPath document = new DocumentPath("sheet1.xml", path);
        assertEquals("/xl/worksheets/sheet1.xml", document.getFullPath());
        document.setFilename("sheet2.xml");
        document.setPath("xl/worksheets/");
        assertEquals("/xl/worksheets/sheet2.xml", document.getFullPath());
    }

    @Test
    @DisplayName("Shared strings retain the first index and insertion order, and PlainText equality follows its value")
    void sharedStringsRetainFirstIndexAndInsertionOrderTest() {
        SortedMap strings = new SortedMap();
        PlainText first = new PlainText("first");
        PlainText second = new PlainText("second");
        assertEquals("0", strings.add(first, "0"));
        assertEquals("1", strings.add(second, "1"));
        assertEquals("0", strings.add(new PlainText("first"), "2"));
        assertEquals(2, strings.size());
        assertEquals(List.of(first, second), StreamSupport.stream(strings.getKeys().spliterator(), false).toList());

        PlainText text = new PlainText(null);
        assertFalse(text.equals(first));
        text.setValue("first");
        assertEquals(first.getValue(), text.getValue());
        assertEquals(first, text);
    }

    @Test
    @DisplayName("Worksheet package parts sort by order and derive zero-based worksheet indexes")
    void packagePartOrderAndWorksheetIndexTest() {
        int sheetOrder = PackagePartDefinition.WORKSHEET_PACKAGE_PART_START_INDEX;
        PackagePartDefinition first = new PackagePartDefinition(
                PackagePartType.WORKSHEET, sheetOrder,
                "sheet1.xml", "xl/worksheets/", "application/xml", "http://example.test/worksheet"
        );
        PackagePartDefinition second = new PackagePartDefinition(
                PackagePartType.WORKSHEET, sheetOrder + 1,
                "sheet2.xml", "xl/worksheets/", "application/xml", "http://example.test/worksheet"
        );
        assertEquals(0, first.getWorksheetIndex());
        assertEquals(1, second.getWorksheetIndex());
        assertEquals(List.of(first, second), PackagePartDefinition.sort(List.of(second, first)));
    }

    @Test
    @DisplayName("Writer processing data stores the supplied style repository and workbook style manager")
    void writerProcessingDataUsesWorkbookStylesTest() {
        Workbook workbook = new Workbook("test");
        StyleRepository repository = StyleRepository.getInstance();
        WriterProcessingData data = new WriterProcessingData(workbook, repository);
        assertEquals(repository, data.getStyleRepository());
        StyleManager manager = StyleManager.getManagedStyles(workbook);
        data.setStyleManager(manager);
        assertEquals(manager, data.getStyleManager());
    }

    @Test
    @DisplayName("setStyleRepository updates the repository returned by getStyleRepository")
    void setStyleRepositoryTest() {
        WriterProcessingData data = new WriterProcessingData(new Workbook("test"), null);
        StyleRepository repository = StyleRepository.getInstance();
        assertNull(data.getStyleRepository());

        data.setStyleRepository(repository);

        assertSame(repository, data.getStyleRepository());
    }
}
