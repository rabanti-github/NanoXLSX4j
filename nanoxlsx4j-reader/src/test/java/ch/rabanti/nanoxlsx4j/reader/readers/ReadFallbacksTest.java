package ch.rabanti.nanoxlsx4j.reader.readers;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;

import java.io.IOException;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.reader.WorkbookReader;
import ch.rabanti.nanoxlsx4j.styles.Border;
import ch.rabanti.nanoxlsx4j.styles.CellXf;
import ch.rabanti.nanoxlsx4j.styles.Fill;
import ch.rabanti.nanoxlsx4j.styles.Font;

class ReadFallbacksTest {
    @Test
    @DisplayName("Test of the fallback behavior on unexpected border types")
    void readUnknownBorderTypeTest() throws IOException {
        // Cell A1 contains a border style with unknown line type
        // This causes neither in Excel a crash, nor should the library crash
        Cell cell = getCell("unknown_style_enums.xlsx");
        Border border = cell.getCellStyle().getCurrentBorder();
        assertEquals(Border.StyleValue.NONE, border.getTopStyle());
        assertEquals(Border.StyleValue.NONE, border.getBottomStyle());
        assertEquals(Border.StyleValue.NONE, border.getLeftStyle());
        assertEquals(Border.StyleValue.NONE, border.getRightStyle());
        assertEquals(Border.StyleValue.NONE, border.getDiagonalStyle());
    }

    @Test
    @DisplayName("Test of the fallback behavior on unexpected pattern fill types")
    void readUnknownPatternFillTypeTest() throws IOException {
        // The file contains a pattern fill definition with an unknown value
        // This causes neither in Excel a crash, nor should the library crash
        Cell cell = getCell("unknown_style_enums.xlsx");
        assertEquals(Fill.PatternValue.NONE, cell.getCellStyle().getCurrentFill().getPatternFill());
    }

    @Test
    @DisplayName("Test of the fallback behavior on unexpected vertical align font types")
    void readUnknownFontVerticalAlignTypeTest() throws IOException {
        // The file contains a font definition with an unknown vertical align value
        // This causes an auto-fixing action in Excel (but not a crash). The library will auto-fix this too
        Cell cell = getCell("unknown_style_enums.xlsx");
        assertEquals(Font.VerticalTextAlignValue.NONE, cell.getCellStyle().getCurrentFont().getVerticalAlign());
    }

    @Test
    @DisplayName("Test of the fallback behavior on unexpected horizontal align cellXF types")
    void readUnknownCellXfHorizontalAlignTypeTest() throws IOException {
        // The file contains a CellXF definition with an unknown horizontal align value
        // This causes neither in Excel a crash, nor should the library crash
        Cell cell = getCell("unknown_style_enums.xlsx");
        assertEquals(CellXf.HorizontalAlignValue.NONE, cell.getCellStyle().getCurrentCellXf().getHorizontalAlign());
    }

    @Test
    @DisplayName("Test of the fallback behavior on unexpected vertical align cellXF types")
    void readUnknownCellXfVerticalAlignTypeTest() throws IOException {
        // The file contains a CellXF definition with an unknown vertical align value
        // This causes neither in Excel a crash, nor should the library crash
        Cell cell = getCell("unknown_style_enums.xlsx");
        assertEquals(CellXf.VerticalAlignValue.NONE, cell.getCellStyle().getCurrentCellXf().getVerticalAlign());
    }

    @Test
    @DisplayName("Test of the fallback behavior on missing ID references in the CellXF section")
    void ignoreMissingStyleRefsTest() throws IOException {
        // The file contains 5 complex styles (and 1 default style), assigned to 5 cells. In the CellXF
        // section is for each style one particular reference ID (e.g. fontId) omitted. This should not
        // lead to a crash
        Workbook workbook = ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(
                ReaderFixtures.open("omitted_style_refs.xlsx"));
        assertNotNull(workbook.getWorksheet(0).getCells().get("A1").getCellStyle());
        assertNotNull(workbook.getWorksheet(0).getCells().get("A2").getCellStyle());
        assertNotNull(workbook.getWorksheet(0).getCells().get("A3").getCellStyle());
        assertNotNull(workbook.getWorksheet(0).getCells().get("A4").getCellStyle());
        assertNotNull(workbook.getWorksheet(0).getCells().get("A5").getCellStyle());
    }

    @Test
    @DisplayName("Test of the reader handling when a theme color is malformed/unknown")
    void unknownThemeColorTest() throws IOException {
        Workbook workbook = ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(
                ReaderFixtures.open("malformed_theme_color.xlsx"));
        assertNotNull(workbook);
        assertNull(workbook.getWorkbookTheme().getColors().getDark1());
    }

    private static Cell getCell(String resourceName) throws IOException {
        Workbook workbook = WorkbookReader.load(ReaderFixtures.open(resourceName));
        return workbook.getWorksheet(0).getCells().get("A1");
    }
}
