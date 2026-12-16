/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.colors.SrgbColor;
import ch.rabanti.nanoxlsx4j.colors.SystemColor;
import ch.rabanti.nanoxlsx4j.internal.interfaces.BaseColor;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.BaseWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.ColorWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginWriter;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.themes.ColorScheme;
import ch.rabanti.nanoxlsx4j.themes.Theme;
import ch.rabanti.nanoxlsx4j.utils.ParserUtils;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlElement;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlUtils;

/**
 * Generates the theme XML part of an XLSX file.
 */
@NanoXlsxPlugin(pluginUuid = PluginUUID.THEME_WRITER)
class ThemeWriter implements PluginWriter {

    private Workbook workbook;
    private XmlElement properties;
    @SuppressWarnings("unused")
    private ColorWriter colorWriter;

    @Override
    public Workbook getWorkbook() {
        return workbook;
    }

    @Override
    public void setWorkbook(Workbook workbook) {
        this.workbook = workbook;
    }

    @Override
    public XmlElement getProperties() {
        return properties;
    }

    @Override
    public void init(BaseWriter baseWriter) {
        workbook = baseWriter.getWorkbook();
        colorWriter = WriterPluginHandler.resolvePlugin(
                PluginUUID.COLOR_WRITER, ColorWriter.class,
                new ch.rabanti.nanoxlsx4j.writer.internal.writers.ColorWriter()
        );
    }

    @Override
    public void execute() {
        Theme workbookTheme = workbook.getWorkbookTheme();
        properties = XmlElement.createElement("theme", "a");
        properties.addNameSpaceAttribute("a", "xmlns", "http://schemas.openxmlformats.org/drawingml/2006/main");
        properties.addAttribute("name", XmlUtils.sanitizeXmlValue(workbookTheme.getName()));
        XmlElement themeElements = properties.addChildElement("themeElements", "a");
        themeElements.addChildElement(getColorSchemeElement(workbookTheme.getColors()));

        WriterPluginHandler.handleInlineQueuePlugins(
                themeElements, workbook, PluginUUID.THEME_INLINE_WRITER);
    }

    private static XmlElement getColorSchemeElement(ColorScheme scheme) {
        XmlElement colorScheme = XmlElement.createElementWithAttribute(
                "clrScheme", "name", XmlUtils.sanitizeXmlValue(scheme.getName()), "a");
        colorScheme.addChildElement(getColor("dk1", scheme.getDark1(), "a"));
        colorScheme.addChildElement(getColor("lt1", scheme.getLight1(), "a"));
        colorScheme.addChildElement(getColor("dk2", scheme.getDark2(), "a"));
        colorScheme.addChildElement(getColor("lt2", scheme.getLight2(), "a"));
        colorScheme.addChildElement(getColor("accent1", scheme.getAccent1(), "a"));
        colorScheme.addChildElement(getColor("accent2", scheme.getAccent2(), "a"));
        colorScheme.addChildElement(getColor("accent3", scheme.getAccent3(), "a"));
        colorScheme.addChildElement(getColor("accent4", scheme.getAccent4(), "a"));
        colorScheme.addChildElement(getColor("accent5", scheme.getAccent5(), "a"));
        colorScheme.addChildElement(getColor("accent6", scheme.getAccent6(), "a"));
        colorScheme.addChildElement(getColor("hlink", scheme.getHyperlink(), "a"));
        colorScheme.addChildElement(getColor("folHlink", scheme.getFollowedHyperlink(), "a"));
        return colorScheme;
    }

    private static XmlElement getColor(String name, BaseColor color, String prefix) {
        XmlElement colorElement = XmlElement.createElement(name, prefix);
        if (color instanceof SystemColor systemColor) {
            XmlElement systemColorElement = colorElement.addChildElementWithAttribute(
                    "sysClr", "val", systemColor.getStringValue(), "a");
            if (!ParserUtils.isNullOrEmpty(systemColor.getLastColor())) {
                systemColorElement.addAttribute("lastClr", systemColor.getLastColor());
            }
        } else if (color instanceof SrgbColor srgbColor) {
            colorElement.addChildElementWithAttribute("srgbClr", "val", srgbColor.getStringValue(), "a");
        }
        return colorElement;
    }
}
