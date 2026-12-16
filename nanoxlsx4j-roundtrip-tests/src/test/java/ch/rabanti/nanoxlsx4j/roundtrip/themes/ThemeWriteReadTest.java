package ch.rabanti.nanoxlsx4j.roundtrip.themes;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNotNull;

import java.io.IOException;
import java.util.function.BiConsumer;
import java.util.function.Function;
import java.util.stream.Stream;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.MethodSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.colors.SrgbColor;
import ch.rabanti.nanoxlsx4j.colors.SystemColor;
import ch.rabanti.nanoxlsx4j.internal.interfaces.BaseColor;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.themes.ColorScheme;
import ch.rabanti.nanoxlsx4j.themes.Theme;

class ThemeWriteReadTest {
    @ParameterizedTest
    @DisplayName("Test of the getName and setName functions when saving and loading a workbook")
    @CsvSource(
            value = {
                    "XYZ, XYZ",
                    "' ', ' '",
                    "'', ''",
                    "NULL, ''"},
            nullValues = "NULL"
    )
    void nameTest(String name, String expectedName) throws IOException {
        Theme theme = new Theme(name);
        Workbook workbook = new Workbook();
        workbook.setWorkbookTheme(theme);
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(expectedName, givenWorkbook.getWorkbookTheme().getName());
    }

    @Test
    @DisplayName("Test of the getColors and setColors functions when saving and loading a workbook")
    void colorsTest() throws IOException {
        Theme theme = new Theme("test");
        ColorScheme scheme = new ColorScheme();
        scheme.setName("scheme1");
        scheme.setLight2(new SystemColor(SystemColor.Value.BUTTON_FACE));
        scheme.setDark1(new SrgbColor("ABCD01"));
        theme.setColors(scheme);
        Workbook workbook = new Workbook();
        workbook.setWorkbookTheme(theme);
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals("scheme1", givenWorkbook.getWorkbookTheme().getColors().getName());
        assertEquals(
                new SystemColor(SystemColor.Value.BUTTON_FACE),
                givenWorkbook.getWorkbookTheme().getColors().getLight2()
        );
        assertEquals(new SrgbColor("ABCD01"), givenWorkbook.getWorkbookTheme().getColors().getDark1());
    }

    @Test
    @DisplayName(
            "Test of the getName and setName functions of the theme's color scheme, when saving and loading a " +
                    "workbook"
    )
    void colorSchemeNameTest() throws IOException {
        Theme theme = new Theme("test");
        assertNotNull(theme.getColors());
        assertEquals("default", theme.getColors().getName());
        theme.getColors().setName("test1");
        assertEquals("test1", theme.getColors().getName());
        Workbook workbook = new Workbook();
        workbook.setWorkbookTheme(theme);
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals("test1", givenWorkbook.getWorkbookTheme().getColors().getName());
    }

    @ParameterizedTest
    @MethodSource("colorTestData")
    @DisplayName("Test of the getDark1 and setDark1 functions when saving and loading a workbook")
    void dark1Test(Object colorValue) throws IOException {
        assertColorProperty(colorValue, ColorScheme::setDark1, ColorScheme::getDark1);
    }

    @ParameterizedTest
    @MethodSource("colorTestData")
    @DisplayName("Test of the getLight1 and setLight1 functions when saving and loading a workbook")
    void light1Test(Object colorValue) throws IOException {
        assertColorProperty(colorValue, ColorScheme::setLight1, ColorScheme::getLight1);
    }

    @ParameterizedTest
    @MethodSource("colorTestData")
    @DisplayName("Test of the getDark2 and setDark2 functions when saving and loading a workbook")
    void dark2Test(Object colorValue) throws IOException {
        assertColorProperty(colorValue, ColorScheme::setDark2, ColorScheme::getDark2);
    }

    @ParameterizedTest
    @MethodSource("colorTestData")
    @DisplayName("Test of the getLight2 and setLight2 functions when saving and loading a workbook")
    void light2Test(Object colorValue) throws IOException {
        assertColorProperty(colorValue, ColorScheme::setLight2, ColorScheme::getLight2);
    }

    @ParameterizedTest
    @MethodSource("colorTestData")
    @DisplayName("Test of the getAccent1 and setAccent1 functions when saving and loading a workbook")
    void accent1Test(Object colorValue) throws IOException {
        assertColorProperty(colorValue, ColorScheme::setAccent1, ColorScheme::getAccent1);
    }

    @ParameterizedTest
    @MethodSource("colorTestData")
    @DisplayName("Test of the getAccent2 and setAccent2 functions when saving and loading a workbook")
    void accent2Test(Object colorValue) throws IOException {
        assertColorProperty(colorValue, ColorScheme::setAccent2, ColorScheme::getAccent2);
    }

    @ParameterizedTest
    @MethodSource("colorTestData")
    @DisplayName("Test of the getAccent3 and setAccent3 functions when saving and loading a workbook")
    void accent3Test(Object colorValue) throws IOException {
        assertColorProperty(colorValue, ColorScheme::setAccent3, ColorScheme::getAccent3);
    }

    @ParameterizedTest
    @MethodSource("colorTestData")
    @DisplayName("Test of the getAccent4 and setAccent4 functions when saving and loading a workbook")
    void accent4Test(Object colorValue) throws IOException {
        assertColorProperty(colorValue, ColorScheme::setAccent4, ColorScheme::getAccent4);
    }

    @ParameterizedTest
    @MethodSource("colorTestData")
    @DisplayName("Test of the getAccent5 and setAccent5 functions when saving and loading a workbook")
    void accent5Test(Object colorValue) throws IOException {
        assertColorProperty(colorValue, ColorScheme::setAccent5, ColorScheme::getAccent5);
    }

    @ParameterizedTest
    @MethodSource("colorTestData")
    @DisplayName("Test of the getAccent6 and setAccent6 functions when saving and loading a workbook")
    void accent6Test(Object colorValue) throws IOException {
        assertColorProperty(colorValue, ColorScheme::setAccent6, ColorScheme::getAccent6);
    }

    @ParameterizedTest
    @MethodSource("colorTestData")
    @DisplayName("Test of the getHyperlink and setHyperlink functions when saving and loading a workbook")
    void hyperlinkTest(Object colorValue) throws IOException {
        assertColorProperty(colorValue, ColorScheme::setHyperlink, ColorScheme::getHyperlink);
    }

    @ParameterizedTest
    @MethodSource("colorTestData")
    @DisplayName(
            "Test of the getFollowedHyperlink and setFollowedHyperlink functions when saving and loading a " +
                    "workbook"
    )
    void followedHyperlinkTest(Object colorValue) throws IOException {
        assertColorProperty(colorValue, ColorScheme::setFollowedHyperlink, ColorScheme::getFollowedHyperlink);
    }

    private static Stream<Object> colorTestData() {
        return Stream.of(
                "FFFFFF", "000000", "ABCDEF",
                SystemColor.Value.ACTIVE_CAPTION, SystemColor.Value.GRAY_TEXT, SystemColor.Value.WINDOW
        );
    }

    private void assertColorProperty(
            Object colorValue, BiConsumer<ColorScheme, BaseColor> setColor,
            Function<ColorScheme, BaseColor> getColor
    ) throws IOException {
        Theme theme = new Theme("test");
        BaseColor color = colorValue instanceof String rgb
                ? new SrgbColor(rgb)
                : new SystemColor((SystemColor.Value) colorValue);
        setColor.accept(theme.getColors(), color);
        Workbook workbook = new Workbook();
        workbook.setWorkbookTheme(theme);
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(color, getColor.apply(givenWorkbook.getWorkbookTheme().getColors()));
    }
}
