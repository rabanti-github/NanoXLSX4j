package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.UncheckedIOException;
import java.nio.charset.StandardCharsets;
import java.util.List;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.reader.internal.structures.StyleReaderContainer;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.styles.Border;
import ch.rabanti.nanoxlsx4j.styles.CellXf;
import ch.rabanti.nanoxlsx4j.styles.Fill;
import ch.rabanti.nanoxlsx4j.styles.Font;
import ch.rabanti.nanoxlsx4j.styles.NumberFormat;
import ch.rabanti.nanoxlsx4j.styles.Style;

class StyleReaderTest {

    private static final String NUMBER_FORMAT_XML = """
            <styleSheet>
              <numFmts count="1">
                <numFmt numFmtId="169" formatCode="Does not matter"/>
              </numFmts>
              <fonts count="1">
                <font>
                  <sz val="9"/>
                  <color rgb="FF000000"/>
                  <name val="Arial"/>
                  <family val="2"/>
                  <charset val="238"/>
                </font>
              </fonts>
              <fills count="1">
                <fill><patternFill patternType="none"/></fill>
              </fills>
              <borders count="1">
                <border><left/><right/><top/><bottom/><diagonal/></border>
              </borders>
              <cellXfs count="15">
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="20" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="14" fontId="0" fillId="0" borderId="0"/>
              </cellXfs>
            </styleSheet>
            """;

    @Test
    @DisplayName("getWorkbook returns the workbook assigned through setWorkbook")
    void workbookGetSetTest() {
        StyleReader reader = new StyleReader();
        Workbook workbook = new Workbook("sheet1");

        reader.setWorkbook(workbook);

        assertSame(workbook, reader.getWorkbook());
    }

    @Test
    @DisplayName("getOptions returns the options assigned through setOptions")
    void optionsGetSetTest() {
        StyleReader reader = new StyleReader();
        ReaderOptions options = new ReaderOptions();

        reader.setOptions(options);

        assertSame(options, reader.getOptions());
    }

    @Test
    @DisplayName("getInlinePluginHandler returns the handler assigned through setInlinePluginHandler")
    void inlinePluginHandlerGetSetTest() {
        StyleReader reader = new StyleReader();
        InlineReaderHandler handler = ReaderPluginHandler::handleInlineQueuePlugins;

        reader.setInlinePluginHandler(handler);

        assertSame(handler, reader.getInlinePluginHandler());
    }

    @ParameterizedTest
    @DisplayName("Test of dynamically created number formats from styles containing numFmtId")
    @ValueSource(
            ints = {
                    0,
                    14,
                    20}
    )
    void createdImplicitNumberFormatExistsWithCorrectId(int formatId) {
        StyleReaderContainer container = readStyles(NUMBER_FORMAT_XML);
        NumberFormat numberFormat = container.getNumberFormat(formatId);
        assertNotNull(numberFormat);
        assertEquals(formatId, numberFormat.getInternalId().orElseThrow());
    }

    @ParameterizedTest
    @DisplayName("Test of dynamically created number formats from styles containing numFmtId")
    @ValueSource(
            ints = {
                    1,
                    2,
                    3,
                    4,
                    5,
                    6,
                    7,
                    8,
                    9,
                    10,
                    11,
                    12,
                    13}
    )
    void numberFormatNotInSourceAreNotPresent(int formatId) {
        StyleReaderContainer container = readStyles(NUMBER_FORMAT_XML);
        assertNull(container.getNumberFormat(formatId));
    }

    @Test
    @DisplayName("Test of reusing dynamically created number formats from styles")
    void implicitNumberFormatBeingReUsed() {
        StyleReaderContainer container = readStyles(NUMBER_FORMAT_XML);
        Style zeroStyle = container.getStyle(0);
        Style firstStyle = container.getStyle(1);

        assertSame(zeroStyle.getCurrentNumberFormat(), firstStyle.getCurrentNumberFormat());
    }

    @Test
    @DisplayName("Test of reusing dynamically created number formats from styles containing numFmtId")
    void implicitNumberFormatBeingReUsed2() {
        StyleReaderContainer container = readStyles(NUMBER_FORMAT_XML);
        NumberFormat numberFormat = container.getNumberFormat(0);

        // Java has one getStyle overload. Check that both styles share the registered numFmtId 0 instance.
        assertSame(numberFormat, container.getStyle(0).getCurrentNumberFormat());
        assertSame(numberFormat, container.getStyle(1).getCurrentNumberFormat());
    }

    @Test
    @DisplayName("Test of dynamically created number formats from styles containing numFmtId")
    void dateTimeImplicitNumberFormatAfter14ZeroNumberFormats() {
        StyleReaderContainer container = readStyles(NUMBER_FORMAT_XML);
        assertEquals(15, container.getStyleCount());

        NumberFormat.FormatNumber formatNumber = container.getStyle(14).getCurrentNumberFormat().getNumber();
        // The Java WorksheetReader classifies dates through NumberFormat.isDateFormat.
        assertTrue(NumberFormat.isDateFormat(formatNumber));
        assertEquals(NumberFormat.FormatNumber.FORMAT_14, formatNumber);
    }

    @Test
    @DisplayName("Test of border side reading with style attribute and rgb color element")
    void borderSideWithStyleAndRgbColorIsRead() {
        String borderXml = buildBorderXml("<left style=\"thin\"><color rgb=\"FFFF0000\"/></left>");
        Border border = readFirstBorder(borderXml);
        assertEquals(Border.StyleValue.THIN, border.getLeftStyle());
        assertEquals("FFFF0000", border.getLeftColor());
    }

    @Test
    @DisplayName("Test of border side reading with color element but no rgb attribute keeps default color")
    void borderSideWithColorElementButNoRgbKeepsDefaultColor() {
        String borderXml = buildBorderXml("<left style=\"thin\"><color indexed=\"0\"/></left>");
        Border border = readFirstBorder(borderXml);
        assertEquals(Border.StyleValue.THIN, border.getLeftStyle());
        assertEquals(Border.DEFAULT_BORDER_COLOR, border.getLeftColor());
    }

    @Test
    @DisplayName("Test of border side reading with non-empty side but no color child keeps default color")
    void borderSideNonEmptyWithoutColorChildKeepsDefaultColor() {
        String borderXml = buildBorderXml("<left style=\"dashed\"><unknown/></left>");
        Border border = readFirstBorder(borderXml);
        assertEquals(Border.StyleValue.DASHED, border.getLeftStyle());
        assertEquals(Border.DEFAULT_BORDER_COLOR, border.getLeftColor());
    }

    @Test
    @DisplayName("Style sections skip unsupported elements and read the following entries")
    void unsupportedStyleElementsTest() {
        StyleReaderContainer container = readStyles("""
                <styleSheet xmlns="%s">
                  <numFmts>
                    <ignored numFmtId="168" formatCode="0.0"/>
                    <numFmt numFmtId="169" formatCode="0.00"/>
                  </numFmts>
                  <fonts>
                    <ignored/>
                    <font><name val="Arial"/></font>
                  </fonts>
                  <fills>
                    <ignored/>
                    <fill><gradientFill/></fill>
                    <fill><patternFill patternType="solid"/></fill>
                  </fills>
                  <borders>
                    <ignored/>
                    <border><horizontal style="thick"/><left style="thin"/></border>
                  </borders>
                  <cellXfs>
                    <ignored/>
                    <xf numFmtId="169" borderId="0" fillId="1" fontId="0">
                      <alignment horizontal="center"/>
                    </xf>
                  </cellXfs>
                  <colors>
                    <indexedColors><rgbColor rgb="FFFF0000"/></indexedColors>
                    <mruColors><color rgb="FF00FF00"/></mruColors>
                  </colors>
                </styleSheet>
                """.formatted(ReaderXmlFixtures.SPREADSHEET_NAMESPACE));

        assertNull(container.getNumberFormat(168));
        assertEquals("0.00", container.getNumberFormat(169).getCustomFormatCode());
        assertEquals("Arial", container.getFont(0).getName());
        assertEquals(Fill.PatternValue.NONE, container.getFill(0).getPatternFill());
        assertEquals(Fill.PatternValue.SOLID, container.getFill(1).getPatternFill());
        assertEquals(Border.StyleValue.THIN, container.getBorder(0).getLeftStyle());
        assertEquals(1, container.getStyleCount());
        Style style = container.getStyle(0);
        assertSame(container.getNumberFormat(169), style.getCurrentNumberFormat());
        assertSame(container.getFont(0), style.getCurrentFont());
        assertSame(container.getFill(1), style.getCurrentFill());
        assertSame(container.getBorder(0), style.getCurrentBorder());
        assertEquals(CellXf.HorizontalAlignValue.CENTER, style.getCurrentCellXf().getHorizontalAlign());
        assertEquals(List.of("FF00FF00"), container.getMruColors());
    }

    @Test
    @DisplayName("A cell style uses defaults for missing border, fill, and font references")
    void missingStyleComponentsTest() {
        StyleReaderContainer container = readStyles("""
                <styleSheet>
                  <fonts><font><name val="Arial"/></font></fonts>
                  <fills><fill><patternFill patternType="solid"/></fill></fills>
                  <borders><border><left style="thin"/></border></borders>
                  <cellXfs><xf borderId="5" fillId="5" fontId="5"/></cellXfs>
                </styleSheet>
                """);

        Style style = container.getStyle(0);
        assertEquals(Border.StyleValue.NONE, style.getCurrentBorder().getLeftStyle());
        assertEquals(Fill.DEFAULT_PATTERN_FILL, style.getCurrentFill().getPatternFill());
        assertEquals(Font.DEFAULT_FONT_NAME, style.getCurrentFont().getName());
    }

    @Test
    @DisplayName("Unknown font family and charset codes use their fallback values")
    void unknownFontFamilyAndCharsetTest() {
        StyleReaderContainer container = readStyles("""
                <styleSheet>
                  <fonts><font><family val="999"/><charset val="999"/></font></fonts>
                </styleSheet>
                """);

        Font font = container.getFont(0);
        assertEquals(Font.FontFamilyValue.NOT_APPLICABLE, font.getFamily());
        assertEquals(Font.CharsetValue.APPLICATION_DEFINED, font.getCharset());
    }

    @Test
    @DisplayName("The style reader reports an XML parsing error for a truncated font list")
    void truncatedStyleFontsTest() {
        StyleReader reader = new StyleReader();
        Workbook workbook = new Workbook("sheet1");
        var xml = ReaderXmlFixtures.truncatedXml(
                "styleSheet", ReaderXmlFixtures.SPREADSHEET_NAMESPACE,
                "<fonts count=\"1\"><font><name val=\"Calibri\"/>"
        );
        reader.init(xml, workbook, new ReaderOptions(), null);

        UncheckedIOException failure = assertThrows(UncheckedIOException.class, reader::execute);

        assertInstanceOf(XMLStreamException.class, failure.getCause().getCause());
        assertNull(workbook.getAuxiliaryData().getData(
                PluginUUID.STYLE_READER, PluginUUID.STYLE_ENTITY, StyleReaderContainer.class));
    }

    @Test
    @DisplayName("moveToChild returns false if the cursor runs out of events before the parent closes")
    void moveToChildCursorExhaustedTest() throws Exception {
        var moveToChild = StyleReader.class.getDeclaredMethod("moveToChild", XMLStreamReader.class, String.class);
        moveToChild.setAccessible(true);
        // StAX throws on truncated XML, so simulate a cursor that reports exhaustion instead.
        XMLStreamReader cursor = ReaderXmlFixtures.cursorExhaustedAfterEndElement("<fonts><font/></fonts>", "font");
        try {
            cursor.nextTag();
            cursor.nextTag();

            assertFalse((Boolean) moveToChild.invoke(null, cursor, "fonts"));
            assertTrue(cursor.isEndElement());
            assertEquals("font", cursor.getLocalName());
        } finally {
            cursor.close();
        }
    }

    private static String buildBorderXml(String leftSideXml) {
        return """
                <styleSheet>
                  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
                  <fills count="2">
                    <fill><patternFill patternType="none"/></fill>
                    <fill><patternFill patternType="gray125"/></fill>
                  </fills>
                  <borders count="1"><border>%s<right/><top/><bottom/><diagonal/></border></borders>
                  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>
                </styleSheet>
                """.formatted(leftSideXml);
    }

    private static Border readFirstBorder(String borderXml) {
        return readStyles(borderXml).getBorder(0);
    }

    private static StyleReaderContainer readStyles(String xml) {
        Workbook workbook = new Workbook("test");
        StyleReader styleReader = new StyleReader();
        PluginLoader.initialize();
        styleReader.init(
                new ByteArrayInputStream(xml.getBytes(StandardCharsets.UTF_8)),
                workbook, new ReaderOptions(), ReaderPluginHandler::handleInlineQueuePlugins
        );
        styleReader.execute();
        return workbook.getAuxiliaryData().getData(
                PluginUUID.STYLE_READER, PluginUUID.STYLE_ENTITY, StyleReaderContainer.class);
    }
}
