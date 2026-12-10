package ch.rabanti.nanoxlsx4j.themes;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotEquals;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertTrue;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.NullSource;
import org.junit.jupiter.params.provider.ValueSource;
import ch.rabanti.nanoxlsx4j.colors.SrgbColor;
import ch.rabanti.nanoxlsx4j.internal.interfaces.BaseColor;

public class ThemeTest {

    @ParameterizedTest
    @DisplayName("Test of the get and set function of the name property")
    @NullSource
    @ValueSource(
            strings = {
                    "XYZ",
                    " ",
                    ""}
    )
    void nameTest(String value) {
        Theme theme = new Theme("defaultName");
        assertEquals("defaultName", theme.getName());
        theme.setName(value);
        assertEquals(value, theme.getName());
    }

    @Test
    @DisplayName("Test of the get and set function of the colors property")
    void colorsTest() {
        Theme theme = new Theme("defaultName");
        assertNotNull(theme.getColors());
        assertEquals(Theme.getDefaultTheme().getColors(), theme.getColors());
        ColorScheme scheme = Theme.getDefaultTheme().getColors();
        scheme.setAccent3(new SrgbColor("00AABBCC"));
        theme.setColors(scheme);
        assertEquals(scheme, theme.getColors());
    }

    @Test
    @DisplayName("Test of the get function of the isDefaultTheme property")
    void isDefaultTest() {
        Theme theme = new Theme("defaultName");
        assertFalse(theme.isDefaultTheme());

        Theme theme2 = new Theme("defaultName", true);
        assertTrue(theme2.isDefaultTheme());

        Theme theme3 = new Theme("defaultName", false);
        assertFalse(theme3.isDefaultTheme());
    }

    @Test
    @DisplayName("Test of the equals() implementation for equality")
    void themeEqualsTest() {
        Theme theme1 = new Theme("TestTheme");
        Theme theme2 = new Theme("TestTheme");

        BaseColor newDark1 = new SrgbColor("123456");
        BaseColor newAccent1 = new SrgbColor("654321");
        BaseColor newHyperlink = new SrgbColor("ABC123");

        theme1.getColors().setDark1(newDark1);
        theme1.getColors().setAccent1(newAccent1);
        theme1.getColors().setHyperlink(newHyperlink);

        theme2.getColors().setDark1(newDark1);
        theme2.getColors().setAccent1(newAccent1);
        theme2.getColors().setHyperlink(newHyperlink);

        assertTrue(theme1.equals(theme2));
    }

    @Test
    @DisplayName("Test of the equals method on inequality (object level)")
    void ThemeEqualsTestFalse() {
        Theme theme = new Theme("test");
        assertNotEquals(theme, "ABC"); // don't flip statement
    }

    @Test
    @DisplayName("Test of the hashCode() implementation for equality")
    void themeHashcodeTest() {
        Theme theme1 = new Theme("TestTheme");
        Theme theme2 = new Theme("TestTheme");

        BaseColor newDark1 = new SrgbColor("123456");
        BaseColor newAccent1 = new SrgbColor("654321");
        BaseColor newHyperlink = new SrgbColor("ABC123");

        theme1.getColors().setDark1(newDark1);
        theme1.getColors().setAccent1(newAccent1);
        theme1.getColors().setHyperlink(newHyperlink);

        theme2.getColors().setDark1(newDark1);
        theme2.getColors().setAccent1(newAccent1);
        theme2.getColors().setHyperlink(newHyperlink);

        assertEquals(theme1.hashCode(), theme2.hashCode());
    }
}
