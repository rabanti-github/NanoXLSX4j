/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import java.util.ArrayList;
import java.util.List;

import ch.rabanti.nanoxlsx4j.colors.Color;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginProvider;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.utils.Comparators;
import ch.rabanti.nanoxlsx4j.utils.ParserUtils;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlAttribute;

/**
 * Writes color values as OOXML attributes.
 */
@NanoXlsxPlugin(pluginUuid = PluginUUID.COLOR_WRITER)
class ColorWriter implements ch.rabanti.nanoxlsx4j.internal.interfaces.writer.ColorWriter, PluginProvider {

    @Override
    public Iterable<XmlAttribute> getAttributes(Color color) {
        List<XmlAttribute> attributes = new ArrayList<>();
        String name = getAttributeName(color);
        if (name != null) {
            attributes.add(XmlAttribute.createAttribute(name, getAttributeValue(color)));
        }
        if (useTintAttribute(color)) {
            attributes.add(XmlAttribute.createAttribute("tint", getTintAttributeValue(color)));
        }
        return attributes;
    }

    @Override
    public String getAttributeName(Color color) {
        return switch (color.getType()) {
            case AUTO -> "auto";
            case RGB -> "rgb";
            case INDEXED -> "indexed";
            case THEME -> "theme";
            case SYSTEM -> "system";
            default -> null;
        };
    }

    @Override
    public String getAttributeValue(Color color) {
        return switch (color.getType()) {
            case AUTO -> "1";
            case RGB -> color.getRgbColor().getStringValue();
            case INDEXED -> color.getIndexedColor().getStringValue();
            case THEME -> color.getThemeColor().getStringValue();
            case SYSTEM -> color.getSystemColor().getStringValue();
            default -> null;
        };
    }

    @Override
    public String getTintAttributeValue(Color color) {
        Double tint = color.getTint();
        return tint == null || Comparators.isZero(tint) ? null : ParserUtils.toString(tint);
    }

    @Override
    public boolean useTintAttribute(Color color) {
        return color != null
                && color.getType() == Color.ColorType.THEME
                && color.getTint() != null
                && !Comparators.isZero(color.getTint());
    }
}
