package ch.rabanti.nanoxlsx4j.roundtrip.worksheets;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.IOException;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Address;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.utils.DataUtils;

class ViewWriteReadTest {
    @ParameterizedTest
    @CsvSource(
            value = {
                    "27, NULL, 0",
                    "100, NULL, 0",
                    "0, NULL, 0",
                    "27, TOP_LEFT, 0",
                    "100, BOTTOM_LEFT, 0",
                    "0, TOP_RIGHT, 0"
            },
            nullValues = "NULL"
    )
    @DisplayName("Test of the 'getPaneSplitTopHeight' property when writing and reading a worksheet")
    void paneSplitTopHeightWriteReadTest(float height, Worksheet.WorksheetPane activePane, int sheetIndex)
            throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        for (int i = 0; i <= sheetIndex; i++) {
            if (sheetIndex == i) {
                workbook.setCurrentWorksheet(i);
                workbook.getCurrentWorksheet().setHorizontalSplit(height, new Address("A2"), activePane);
            }
        }
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(height, givenWorksheet.getPaneSplitTopHeight().orElse(null));
    }

    @ParameterizedTest
    @CsvSource(
            value = {
                    "0, false, A2, NULL, 0",
                    "1, false, A2, NULL, 0",
                    "15, false, A18, NULL, 0",
                    "0, false, A2, TOP_LEFT, 0",
                    "1, false, A2, BOTTOM_LEFT, 0",
                    "15, false, A18, TOP_RIGHT, 0",
                    "0, true, A2, NULL, 0",
                    "1, true, A2, NULL, 0",
                    "15, true, A18, NULL, 0",
                    "0, true, A2, TOP_LEFT, 0",
                    "1, true, A2, BOTTOM_LEFT, 0",
                    "15, true, A18, TOP_RIGHT, 0"
            },
            nullValues = "NULL"
    )
    @DisplayName(
            "Test of the 'getPaneSplitTopHeight' property defined by a split address, when writing and reading a" +
                    " worksheet"
    )
    void paneSplitTopHeightWriteReadTest2(
            int rowNumber, boolean freeze, String topLeftCellAddress, Worksheet.WorksheetPane activePane,
            int sheetIndex
    ) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        for (int i = 0; i <= sheetIndex; i++) {
            if (sheetIndex == i) {
                workbook.setCurrentWorksheet(i);
                workbook.getCurrentWorksheet()
                        .setHorizontalSplit(rowNumber, freeze, new Address(topLeftCellAddress), activePane);
            }
        }
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertRowSplit(rowNumber, freeze, givenWorksheet);
    }

    @Test
    @DisplayName(
            "Test of the 'getPaneSplitTopHeight' property defined by a split address with custom row heights, " +
                    "when writing and reading a worksheet"
    )
    void paneSplitTopHeightsWriteReadTest3() throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(0);
        workbook.getCurrentWorksheet().setRowHeight(0, 18f);
        workbook.getCurrentWorksheet().setRowHeight(2, 22.5f);
        workbook.getCurrentWorksheet()
                .setHorizontalSplit(4, false, new Address("D1"), Worksheet.WorksheetPane.TOP_LEFT);

        float expectedHeight = 0f;
        for (int i = 0; i < 4; i++) {
            if (workbook.getCurrentWorksheet().getRowHeights().containsKey(i)) {
                expectedHeight += DataUtils.getInternalRowHeight(workbook.getCurrentWorksheet().getRowHeights().get(i));
            } else {
                expectedHeight += DataUtils.getInternalRowHeight(Worksheet.DEFAULT_WORKSHEET_ROW_HEIGHT);
            }

        }
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, 0);
        // There may be a deviation by rounding
        float delta = Math.abs(expectedHeight - givenWorksheet.getPaneSplitTopHeight().orElseThrow());
        assertTrue(delta < 0.15);
        assertNull(givenWorksheet.getFreezeSplitPanes().orElse(null));
    }

    @ParameterizedTest
    @CsvSource(
            value = {
                    "27, NULL, 0",
                    "100, NULL, 0",
                    "10, NULL, 0",
                    "27, TOP_LEFT, 0",
                    "100, TOP_LEFT, 0",
                    "0, TOP_LEFT, 0"
            },
            nullValues = "NULL"
    )
    @DisplayName("Test of the 'getPaneSplitLeftWidth' property when writing and reading a worksheet")
    void paneSplitLeftWidthWriteReadTest(float width, Worksheet.WorksheetPane activePane, int sheetIndex)
            throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        for (int i = 0; i <= sheetIndex; i++) {
            if (sheetIndex == i) {
                workbook.setCurrentWorksheet(i);
                workbook.getCurrentWorksheet().setVerticalSplit(width, new Address("A2"), activePane);
            }
        }
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        // There may be a deviation by rounding
        float delta = Math.abs(width - givenWorksheet.getPaneSplitLeftWidth().orElseThrow());
        assertTrue(delta < 0.1);
    }

    @ParameterizedTest
    @CsvSource(
            value = {
                    "0, false, A2, NULL, 0",
                    "1, false, B2, NULL, 0",
                    "5, false, G2, NULL, 0",
                    "0, false, A2, TOP_LEFT, 0",
                    "1, false, B2, BOTTOM_LEFT, 0",
                    "5, false, G2, TOP_RIGHT, 0",
                    "0, true, A2, NULL, 0",
                    "1, true, B2, NULL, 0",
                    "5, true, G2, NULL, 0",
                    "0, true, A2, TOP_LEFT, 0",
                    "1, true, B2, BOTTOM_LEFT, 0",
                    "5, true, G2, TOP_RIGHT, 0"
            },
            nullValues = "NULL"
    )
    @DisplayName(
            "Test of the 'getPaneSplitLeftWidth' property defined by a split address, when writing and reading a" +
                    " worksheet"
    )
    void paneSplitLeftWidthWriteReadTest2(
            int columnNumber, boolean freeze, String topLeftCellAddress, Worksheet.WorksheetPane activePane,
            int sheetIndex
    ) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        for (int i = 0; i <= sheetIndex; i++) {
            if (sheetIndex == i) {
                workbook.setCurrentWorksheet(i);
                workbook.getCurrentWorksheet()
                        .setVerticalSplit(columnNumber, freeze, new Address(topLeftCellAddress), activePane);
            }
        }
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertColumnSplit(columnNumber, freeze, givenWorksheet, false);
    }

    @Test
    @DisplayName(
            "Test of the 'getPaneSplitLeftWidth' property defined by a split address with custom column widths, " +
                    "when writing and reading a worksheet"
    )
    void paneSplitLeftWidthWriteReadTest3() throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(0);
        workbook.getCurrentWorksheet().setColumnWidth(0, 18f);
        workbook.getCurrentWorksheet().setColumnWidth(2, 22.5f);
        workbook.getCurrentWorksheet().setVerticalSplit(4, false, new Address("D1"), Worksheet.WorksheetPane.TOP_LEFT);

        float expectedWidth = 0f;
        for (int i = 0; i < 4; i++) {
            if (workbook.getCurrentWorksheet().getColumns().containsKey(i)) {
                expectedWidth += DataUtils.getInternalColumnWidth(
                        workbook.getCurrentWorksheet().getColumns().get(i).getWidth());
            } else {
                expectedWidth += DataUtils.getInternalColumnWidth(Worksheet.DEFAULT_WORKSHEET_COLUMN_WIDTH);
            }

        }
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, 0);
        // There may be a deviation by rounding
        float delta = Math.abs(expectedWidth - givenWorksheet.getPaneSplitLeftWidth().orElseThrow());
        assertTrue(delta < 0.15);
        assertNull(givenWorksheet.getFreezeSplitPanes().orElse(null));
    }

    @ParameterizedTest
    @CsvSource(
            value = {
                    "27, NULL, 0",
                    "100, TOP_LEFT, 0",
                    "0, BOTTOM_LEFT, 0",
                    "27, TOP_RIGHT, 0",
                    "100, BOTTOM_RIGHT, 0"
            },
            nullValues = "NULL"
    )
    @DisplayName("Test of the 'getActivePane' property when writing and reading a worksheet")
    void paneSplitActivePaneWriteReadTest(float height, Worksheet.WorksheetPane activePane, int sheetIndex)
            throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        for (int i = 0; i <= sheetIndex; i++) {
            if (sheetIndex == i) {
                workbook.setCurrentWorksheet(i);
                workbook.getCurrentWorksheet().setHorizontalSplit(height, new Address("A2"), activePane);
            }
        }
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(activePane, givenWorksheet.getActivePane().orElse(null));
    }

    @ParameterizedTest
    @CsvSource(
            value = {
                    "27, NULL, A1, 0",
                    "100, TOP_LEFT, B2, 0",
                    "0, BOTTOM_LEFT, Z15, 0",
                    "27, TOP_RIGHT, $A1, 0",
                    "100, BOTTOM_RIGHT, $D$4, 0"
            },
            nullValues = "NULL"
    )
    @DisplayName("Test of the 'getPaneSplitTopLeftCell' property when writing and reading a worksheet")
    void paneSplitTopLeftCellWriteReadTest(
            float height, Worksheet.WorksheetPane activePane, String topLeftCellAddress, int sheetIndex)
            throws IOException {
        Address topLeftCell = new Address(topLeftCellAddress);
        Workbook workbook = prepareWorkbook(4, "test");
        for (int i = 0; i <= sheetIndex; i++) {
            if (sheetIndex == i) {
                workbook.setCurrentWorksheet(i);
                workbook.getCurrentWorksheet().setHorizontalSplit(height, topLeftCell, activePane);
            }
        }
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(topLeftCell, givenWorksheet.getPaneSplitTopLeftCell().orElse(null));
    }

    @ParameterizedTest
    @CsvSource(
            value = {
                    "27, 0, NULL, 0",
                    "100, 0, NULL, 0",
                    "0, 0, NULL, 0",
                    "27, 27, TOP_LEFT, 0",
                    "100, 27, BOTTOM_LEFT, 0",
                    "0, 27, TOP_RIGHT, 0",
                    "27, 100, NULL, 0",
                    "100, 100, NULL, 0",
                    "0, 100, NULL, 0",
                    "27, NULL, TOP_LEFT, 0",
                    "100, NULL, BOTTOM_LEFT, 0",
                    "0, NULL, TOP_RIGHT, 0",
                    "NULL, 100, NULL, 0",
                    "NULL, 27, NULL, 0",
                    "NULL, 0, NULL, 0",
                    "NULL, NULL, TOP_LEFT, 0"
            },
            nullValues = "NULL"
    )
    @DisplayName(
            "Test of the 'getPaneSplitTopHeight' and 'getPaneSplitLeftWidth' properties (combined X/Y-Split) " +
                    "when writing and reading a worksheet"
    )
    void paneSplitWidthHeightWriteReadTest(
            Float width, Float height, Worksheet.WorksheetPane activePane, int sheetIndex) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        for (int i = 0; i <= sheetIndex; i++) {
            if (sheetIndex == i) {
                workbook.setCurrentWorksheet(i);
                workbook.getCurrentWorksheet().setSplit(width, height, new Address("B2"), activePane);
            }
        }
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(height, givenWorksheet.getPaneSplitTopHeight().orElse(null));
        if (width == null) {
            assertNull(givenWorksheet.getPaneSplitLeftWidth().orElse(null));
        } else {
            // There may be a deviation by rounding
            float delta = Math.abs(width - givenWorksheet.getPaneSplitLeftWidth().orElseThrow());
            assertTrue(delta < 0.1);
        }
    }

    @ParameterizedTest
    @CsvSource(
            value = {
                    "0, 0, false, A2, NULL, 0",
                    "1, 0, false, B2, NULL, 0",
                    "5, 0, false, G2, NULL, 0",
                    "0, 0, false, A2, TOP_LEFT, 0",
                    "1, 0, false, B2, BOTTOM_LEFT, 0",
                    "5, 0, false, G2, TOP_RIGHT, 0",
                    "0, 1, true, A2, NULL, 0",
                    "1, 1, true, B2, NULL, 0",
                    "5, 1, true, G2, NULL, 0",
                    "0, 1, true, A2, TOP_LEFT, 0",
                    "1, 1, true, B2, BOTTOM_LEFT, 0",
                    "5, 1, true, G2, TOP_RIGHT, 0",
                    "0, 15, true, A20, NULL, 0",
                    "1, 15, true, B20, NULL, 0",
                    "5, 15, true, G20, NULL, 0",
                    "0, 15, true, A20, TOP_LEFT, 0",
                    "1, 15, true, B20, BOTTOM_LEFT, 0",
                    "5, 15, true, G20, TOP_RIGHT, 0"
            },
            nullValues = "NULL"
    )
    @DisplayName(
            "Test of the 'getPaneSplitTopHeight' and the 'getPaneSplitLeftWidth' properties (combined X/Y-Split) " +
                    "defined by a split address, when writing and reading a worksheet"
    )
    void paneSplitWidthHeightWriteReadTest2(
            int columnNumber, int rowNumber, boolean freeze, String topLeftCellAddress,
            Worksheet.WorksheetPane activePane, int sheetIndex
    ) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        for (int i = 0; i <= sheetIndex; i++) {
            if (sheetIndex == i) {
                workbook.setCurrentWorksheet(i);
                workbook.getCurrentWorksheet()
                        .setSplit(columnNumber, rowNumber, freeze, new Address(topLeftCellAddress), activePane);
            }
        }
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertColumnSplit(columnNumber, freeze, givenWorksheet, true);
        assertRowSplit(rowNumber, freeze, givenWorksheet);
    }

    @ParameterizedTest
    @CsvSource(
            value = {
                    "true, 0",
                    "false, 0",
                    "true, 2",
                    "false, 2"
            },
            nullValues = "NULL"
    )
    @DisplayName("Test of the 'isShowGridLines' property, when writing and reading a worksheet")
    void showGridLinesWriteReadTest(boolean showGridLines, int sheetIndex) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(sheetIndex);
        workbook.getCurrentWorksheet().setShowGridLines(showGridLines);
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(showGridLines, givenWorksheet.isShowGridLines());
    }

    @ParameterizedTest
    @CsvSource(
            value = {
                    "true, 0",
                    "false, 0",
                    "true, 2",
                    "false, 2"
            },
            nullValues = "NULL"
    )
    @DisplayName("Test of the 'isShowRowColumnHeaders' property, when writing and reading a worksheet")
    void showRowColumnHeadersWriteReadTest(boolean showRowColumnHeaders, int sheetIndex) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(sheetIndex);
        workbook.getCurrentWorksheet().setShowRowColumnHeaders(showRowColumnHeaders);
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(showRowColumnHeaders, givenWorksheet.isShowRowColumnHeaders());
    }

    @ParameterizedTest
    @CsvSource(
            value = {
                    "true, true, PAGE_LAYOUT, 0",
                    "false, true, PAGE_BREAK_PREVIEW, 0",
                    "true, true, NORMAL, 2",
                    "false, false, PAGE_LAYOUT, 2",
                    "true, true, PAGE_BREAK_PREVIEW, 2",
                    "false, true, NORMAL, 1"
            },
            nullValues = "NULL"
    )
    @DisplayName("Test of the 'isShowRuler' property, when writing and reading a worksheet")
    void showRulerWriteReadTest(
            boolean showRuler, boolean expectedShowRuler, Worksheet.SheetViewType viewType, int sheetIndex)
            throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(sheetIndex);
        workbook.getCurrentWorksheet().setViewType(viewType);
        workbook.getCurrentWorksheet().setShowRuler(showRuler);
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(viewType, givenWorksheet.getViewType());
        assertEquals(expectedShowRuler, givenWorksheet.isShowRuler());
    }

    @ParameterizedTest
    @CsvSource(
            value = {
                    "PAGE_LAYOUT, 0",
                    "PAGE_BREAK_PREVIEW, 0",
                    "NORMAL, 0",
                    "PAGE_LAYOUT, 2",
                    "PAGE_BREAK_PREVIEW, 2",
                    "NORMAL, 2"
            },
            nullValues = "NULL"
    )
    @DisplayName("Test of the 'getViewType' property, when writing and reading a worksheet")
    void viewTypeWriteReadTest(Worksheet.SheetViewType viewType, int sheetIndex) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(sheetIndex);
        workbook.getCurrentWorksheet().setViewType(viewType);
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(viewType, givenWorksheet.getViewType());
    }

    @ParameterizedTest
    @CsvSource(
            value = {
                    "NORMAL, 0, 0",
                    "NORMAL, 10, 2",
                    "NORMAL, 100, 0",
                    "NORMAL, 250, 2",
                    "NORMAL, 400, 0",
                    "PAGE_LAYOUT, 0, 2",
                    "PAGE_LAYOUT, 10, 0",
                    "PAGE_LAYOUT, 100, 2",
                    "PAGE_LAYOUT, 250, 0",
                    "PAGE_LAYOUT, 400, 2",
                    "PAGE_BREAK_PREVIEW, 0, 0",
                    "PAGE_BREAK_PREVIEW, 10, 2",
                    "PAGE_BREAK_PREVIEW, 100, 0",
                    "PAGE_BREAK_PREVIEW, 250, 2",
                    "PAGE_BREAK_PREVIEW, 400, 0"
            },
            nullValues = "NULL"
    )
    @DisplayName("Test of the 'getZoomFactor' property, when writing and reading a worksheet")
    void zoomFactorWriteReadTest(Worksheet.SheetViewType viewType, int zoomFactor, int sheetIndex) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(sheetIndex);
        workbook.getCurrentWorksheet().setViewType(viewType);
        workbook.getCurrentWorksheet().setZoomFactor(zoomFactor);
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(viewType, givenWorksheet.getViewType());
        assertEquals(zoomFactor, givenWorksheet.getZoomFactor());
    }

    @ParameterizedTest
    @CsvSource(
            value = {
                    "PAGE_LAYOUT, NORMAL, 0, 0",
                    "PAGE_BREAK_PREVIEW, NORMAL, 10, 2",
                    "PAGE_LAYOUT, NORMAL, 100, 0",
                    "PAGE_BREAK_PREVIEW, NORMAL, 250, 2",
                    "PAGE_LAYOUT, NORMAL, 400, 0",
                    "NORMAL, PAGE_LAYOUT, 0, 2",
                    "PAGE_BREAK_PREVIEW, PAGE_LAYOUT, 10, 0",
                    "NORMAL, PAGE_LAYOUT, 100, 2",
                    "PAGE_BREAK_PREVIEW, PAGE_LAYOUT, 250, 0",
                    "NORMAL, PAGE_LAYOUT, 400, 2",
                    "NORMAL, PAGE_BREAK_PREVIEW, 0, 0",
                    "PAGE_LAYOUT, PAGE_BREAK_PREVIEW, 10, 2",
                    "NORMAL, PAGE_BREAK_PREVIEW, 100, 0",
                    "PAGE_LAYOUT, PAGE_BREAK_PREVIEW, 250, 2",
                    "NORMAL, PAGE_BREAK_PREVIEW, 400, 0"
            },
            nullValues = "NULL"
    )
    @DisplayName("Test of the 'setZoomFactor' function, when writing and reading a worksheet")
    void setZoomFactorWriteReadTest(
            Worksheet.SheetViewType initialViewType, Worksheet.SheetViewType additionalViewType, int zoomFactor,
            int sheetIndex
    ) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(sheetIndex);
        workbook.getCurrentWorksheet().setViewType(initialViewType);
        workbook.getCurrentWorksheet().setZoomFactor(additionalViewType, zoomFactor);
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        if (initialViewType != Worksheet.SheetViewType.NORMAL && additionalViewType != Worksheet.SheetViewType.NORMAL) {
            assertEquals(3, givenWorksheet.getZoomFactors().size());
            assertEquals(100, givenWorksheet.getZoomFactors().get(Worksheet.SheetViewType.NORMAL));
        } else {
            assertEquals(2, givenWorksheet.getZoomFactors().size());
        }
        assertEquals(zoomFactor, givenWorksheet.getZoomFactors().get(additionalViewType));
        assertEquals(100, givenWorksheet.getZoomFactors().get(initialViewType));
    }

    private static void assertColumnSplit(
            int columnNumber, boolean freeze, Worksheet givenWorksheet, boolean xyApplied) {
        if (columnNumber == 0 && !xyApplied) {
            // No split at all (column 0)
            assertNull(givenWorksheet.getPaneSplitAddress().orElse(null));
            assertNull(givenWorksheet.getFreezeSplitPanes().orElse(null));
        } else {
            if (freeze) {
                assertEquals(columnNumber, givenWorksheet.getPaneSplitAddress().orElseThrow().column());
                assertEquals(freeze, givenWorksheet.getFreezeSplitPanes().orElseThrow());
            } else {
                float width = DataUtils.getInternalColumnWidth(Worksheet.DEFAULT_WORKSHEET_COLUMN_WIDTH) * columnNumber;
                if (width == 0) {
                    // Not applied as x split
                    assertNull(givenWorksheet.getPaneSplitLeftWidth().orElse(null));
                } else {
                    // There may be a deviation by rounding
                    float delta = Math.abs(width - givenWorksheet.getPaneSplitLeftWidth().orElseThrow());
                    assertTrue(delta < 0.1);
                }
                assertNull(givenWorksheet.getFreezeSplitPanes().orElse(null));
            }

        }
    }

    private static void assertRowSplit(int rowNumber, boolean freeze, Worksheet givenWorksheet) {
        if (rowNumber == 0) {
            // No split at all (row 0)
            assertNull(givenWorksheet.getPaneSplitAddress().orElse(null));
            assertNull(givenWorksheet.getFreezeSplitPanes().orElse(null));
        } else {
            if (freeze) {
                assertEquals(rowNumber, givenWorksheet.getPaneSplitAddress().orElseThrow().row());
                assertEquals(freeze, givenWorksheet.getFreezeSplitPanes().orElseThrow());
            } else {
                float height = Worksheet.DEFAULT_WORKSHEET_ROW_HEIGHT * rowNumber;
                assertEquals(height, givenWorksheet.getPaneSplitTopHeight().orElse(null));
                assertNull(givenWorksheet.getFreezeSplitPanes().orElse(null));
            }
        }
    }

    private static Workbook prepareWorkbook(int numberOfWorksheets, Object a1Data) {
        Workbook workbook = new Workbook();
        for (int i = 0; i < numberOfWorksheets; i++) {
            workbook.addWorksheet("worksheet" + (i + 1));
            workbook.getCurrentWorksheet().addCell(a1Data, "A1");
        }
        return workbook;
    }

    private static Worksheet writeAndReadWorksheet(Workbook workbook, int worksheetIndex) throws IOException {
        return TestUtils.writeAndReadWorkbook(workbook).getWorksheet(worksheetIndex);
    }
}
