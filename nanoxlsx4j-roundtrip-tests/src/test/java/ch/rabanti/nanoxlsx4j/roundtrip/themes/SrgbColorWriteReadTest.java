package ch.rabanti.nanoxlsx4j.roundtrip.themes;

import static org.junit.jupiter.api.Assertions.assertEquals;

import java.io.IOException;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.colors.SrgbColor;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.themes.Theme;

class SrgbColorWriteReadTest {
    @ParameterizedTest
    @DisplayName("Test of the correct reader parsing of sRGB colors, when saving and loading a workbook")
    @CsvSource(
            {
                    "000000, FF000000",
                    "111111, FF111111",
                    "aaaaaa, FFAAAAAA",
                    "aBcDeF, FFABCDEF",
                    "0A2B3C, FF0A2B3C",
                    "0a2B3c, FF0A2B3C",
                    "ffffff, FFFFFFFF",
                    "FFFFFF, FFFFFFFF"
            }
    )
    void srgbColorReadWriteTest(String givenColor, String expectedColor) throws IOException {
        Theme theme = new Theme("test");
        SrgbColor color = new SrgbColor(givenColor);
        theme.getColors().setDark1(color);
        Workbook workbook = new Workbook();
        workbook.setWorkbookTheme(theme);

        SrgbColor originalColor = (SrgbColor) workbook.getWorkbookTheme().getColors().getDark1();
        assertEquals(expectedColor, originalColor.getColorValue());
        assertEquals(expectedColor, originalColor.getStringValue());

        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        SrgbColor readColor = (SrgbColor) givenWorkbook.getWorkbookTheme().getColors().getDark1();
        assertEquals(expectedColor, readColor.getColorValue());
        assertEquals(expectedColor, readColor.getStringValue());
    }
}
