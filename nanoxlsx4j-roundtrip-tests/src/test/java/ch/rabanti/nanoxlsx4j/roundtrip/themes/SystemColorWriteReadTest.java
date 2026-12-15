package ch.rabanti.nanoxlsx4j.roundtrip.themes;

import static org.junit.jupiter.api.Assertions.assertEquals;

import java.io.IOException;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.colors.SystemColor;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.themes.Theme;

class SystemColorWriteReadTest {
    @ParameterizedTest
    @DisplayName("Test of the correct reader parsing of SystemColors, when saving and loading a workbook")
    @CsvSource(
            {
                    "THREE_DIMENSIONAL_DARK_SHADOW, 111111",
                    "THREE_DIMENSIONAL_LIGHT, 222222",
                    "ACTIVE_BORDER, FFAA05",
                    "ACTIVE_CAPTION, 333333",
                    "APP_WORKSPACE, 444444",
                    "BACKGROUND, 555555",
                    "BUTTON_FACE, 666666",
                    "BUTTON_HIGHLIGHT, 777777",
                    "BUTTON_SHADOW, 888888",
                    "BUTTON_TEXT, 999999",
                    "CAPTION_TEXT, AAAAAA",
                    "GRADIENT_ACTIVE_CAPTION, BBBBBB",
                    "GRADIENT_INACTIVE_CAPTION, CCCCCC",
                    "GRAY_TEXT, DDDDDD",
                    "HIGHLIGHT, EEEEEE",
                    "HIGHLIGHT_TEXT, FFFFFF",
                    "HOT_LIGHT, ABCDEF",
                    "INACTIVE_BORDER, FEDCBA",
                    "INACTIVE_CAPTION, 123123",
                    "INACTIVE_CAPTION_TEXT, 321321",
                    "INFO_BACKGROUND, 456456",
                    "INFO_TEXT, 654654",
                    "MENU, 789789",
                    "MENU_BAR, 987987",
                    "MENU_HIGHLIGHT, 147258",
                    "MENU_TEXT, 852963",
                    "SCROLL_BAR, 369369",
                    "WINDOW, 159159",
                    "WINDOW_FRAME, 951951",
                    "WINDOW_TEXT, 753753"
            }
    )
    void systemColorReadWriteTest(SystemColor.Value colorValue, String lastColor) throws IOException {
        Theme theme = new Theme("test");
        SystemColor color = new SystemColor(colorValue, lastColor);
        theme.getColors().setDark1(color);
        Workbook workbook = new Workbook();
        workbook.setWorkbookTheme(theme);

        SystemColor originalColor = (SystemColor) workbook.getWorkbookTheme().getColors().getDark1();
        assertEquals(colorValue, originalColor.getColorValue());
        assertEquals(lastColor, originalColor.getLastColor());

        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        SystemColor readColor = (SystemColor) givenWorkbook.getWorkbookTheme().getColors().getDark1();
        assertEquals(colorValue, readColor.getColorValue());
        assertEquals(lastColor, readColor.getLastColor());
    }
}
