package ch.rabanti.nanoxlsx4j.roundtrip.misc;

import static org.junit.jupiter.api.Assertions.assertEquals;

import java.io.IOException;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;

class XlsxWriterTest {
    @ParameterizedTest
    @DisplayName("Test of common string cell values when writing a workbook")
    @CsvSource(
            {
                    ",",
                    "'', ''",
                    "' ', ' '",
                    "A, A",
                    "0, 0",
                    "test, test",
                    "ÄÖÜËäöüëőÀÉÈàéèç$£°%°@¢~, ÄÖÜËäöüëőÀÉÈàéèç$£°%°@¢~",
                    "月曜日, 月曜日",
                    "星期一, 星期一",
                    "월요일, 월요일",
                    "понеділок, понеділок",
                    "Понедельник, Понедельник",
                    "Δευτέρα, Δευτέρα",
                    "الاثنين, الاثنين",
                    "יוֹם שֵׁנִי, יוֹם שֵׁנִי",
                    "सोमवार, सोमवार",
                    "Thứ hai, Thứ hai",
                    "ሶኑይ, ሶኑይ",
                    "সোমবাৰ, সোমবাৰ",
                    "วันจันทร์, วันจันทร์",
                    "ორშაბათი, ორშაბათი",
                    "پیر, پیر",
                    "सोमबार, सोमबार",
                    "திங்கட்கிழமை, திங்கட்கிழமை",
                    "دوو شەمە, دوو شەمە",
                    "ថ្ងៃច័ន្ទ, ថ្ងៃច័ន្ទ",
                    "دۈشەنبە, دۈشەنبە",
                    "సోమవారం, సోమవారం",
                    "തിങ്കളാഴ്ച, തിങ്കളാഴ്ച",
                    "တနင်္လာနေ့, တနင်္လာနေ့",
                    "සඳුදා, සඳුදා",
                    "ހޯމަ ދުވަސް, ހޯމަ ދުވަސް",
                    // Surrogate pair
                    "x\uD835\uDC00x, x𝐀x",
                    // NUL replacement
                    "x\0x, x x"
            }
    )
    void stringValueWriteReadTest(String givenString, String expectedString) throws IOException {
        Workbook workbook = new Workbook("worksheet1");
        workbook.getCurrentWorksheet().addCell(givenString, "A1");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(expectedString, givenWorkbook.getCurrentWorksheet().getCells().get("A1").getValue());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'sanitizeXmlValue' method on characters that has to be replaced, when writing a workbook")
    @CsvSource(
            {
                    // Not printable
                    "test, 0x41, testAtest",
                    // "
                    "test, 0x8, test test",
                    // "
                    "test, 0xC, test test",
                    // "
                    "test, 0x1F, test test",
                    // Above valid UTF range
                    "test, 0xD800, test test",
                    // internally saved as &lt;
                    "test, 0x3C, test<test",
                    // internally saved as &gt;
                    "test, 0x3E, test>test",
                    // internally saved as &amp;
                    "test, 0x26, test&test",
            }
    )
    void sanitizeXmlValueTest(String givenPrePostFix, int charToEscape, String expectedText) throws IOException {
        String givenText = givenPrePostFix + (char) charToEscape + givenPrePostFix;
        Workbook workbook = new Workbook("worksheet1");
        workbook.getCurrentWorksheet().addCell(givenText, "A1");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(expectedText, givenWorkbook.getCurrentWorksheet().getCells().get("A1").getValue());
    }

    @ParameterizedTest
    @DisplayName(
            "Test of the 'sanitizeXmlValue' method on characters that has to be replaced in attributes, when " +
                    "writing a workbook"
    )
    @CsvSource(
            {
                    // Not printable
                    "ws, 0x41, wsAws",
                    // "
                    "ws, 0x8, ws ws",
                    // "
                    "ws, 0xC, ws ws",
                    // "
                    "ws, 0x1F, ws ws",
                    // Above valid UTF range
                    "ws, 0xD800, ws ws",
                    // internally saved as &quot;
                    "ws, 0x22, ws\"ws",
                    // internally saved as &lt;
                    "ws, 0x3C, ws<ws",
                    // internally saved as &gt;
                    "ws, 0x3E, ws>ws",
                    // internally saved as &amp;
                    "ws, 0x26, ws&ws"
            }
    )
    void sanitizeXmlValueAttributeTest(String givenPrePostFix, int charToEscape, String expectedText)
            throws IOException {
        String givenName = givenPrePostFix + (char) charToEscape + givenPrePostFix;
        Workbook workbook = new Workbook(givenName);
        workbook.getCurrentWorksheet().addCell(42, "A1");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(expectedText, givenWorkbook.getCurrentWorksheet().getSheetName());
    }
}
