package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayInputStream;
import java.nio.charset.StandardCharsets;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.reader.internal.structures.StyleReaderContainer;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.styles.Border;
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
