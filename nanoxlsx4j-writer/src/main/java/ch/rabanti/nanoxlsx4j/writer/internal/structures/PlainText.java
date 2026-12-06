/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.writer.internal.structures;

import ch.rabanti.nanoxlsx4j.annotations.InternalApi;

import java.util.Objects;

import ch.rabanti.nanoxlsx4j.internal.interfaces.FormattableText;
import ch.rabanti.nanoxlsx4j.utils.ParserUtils;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlElement;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlUtils;

/**
 * Class to wrap unformatted strings as formattable text for the shared string table
 *
 * <p>Remarks: This class is only for internal use. Use the high level API (e.g. class Workbook) to manipulate data and
 * create Excel files</p>
 */
@InternalApi
public class PlainText implements FormattableText {

    private static final String ITEM_TAG_NAME = "si";
    private static final String TEXT_TAG_NAME = "t";
    private static final String PRESERVE_ATTRIBUTE_NAME = "space";
    private static final String PRESERVE_ATTRIBUTE_PREFIX_NAME = "xml";
    private static final String PRESERVE_ATTRIBUTE_VALUE = "preserve";

    private String value;

    /***
     * Gets the unformatted Value (plain text)
     * @return Unformatted text
     */
    String getValue() {
        return value;
    }

    /**
     * Sets the unformatted Value (plain text)
     *
     * @param value Unformatted text
     */
    void setValue(String value) {
        this.value = value;
    }

    /**
     * Gets the main XML element of the formattable text (interface implementation)
     *
     * @return XmlElement instance
     */
    @Override
    public XmlElement GetXmlElement() {
        XmlElement siElement = XmlElement.createElement(ITEM_TAG_NAME);
        if (ParserUtils.isNullOrEmpty(this.value)) {
            siElement.addChildElement(TEXT_TAG_NAME);
            return siElement;
        }
        String val = XmlUtils.sanitizeXmlValue(this.value);
        val = ParserUtils.normalizeNewLines(val);
        XmlElement element = null;
        if (Character.isWhitespace(val.charAt(0)) || Character.isWhitespace(val.charAt(val.length() - 1))) {
            element = XmlElement.createElementWithAttribute(
                    TEXT_TAG_NAME, PRESERVE_ATTRIBUTE_NAME, PRESERVE_ATTRIBUTE_VALUE, "",
                    PRESERVE_ATTRIBUTE_PREFIX_NAME
            );
        } else {
            element = XmlElement.createElement(TEXT_TAG_NAME);
        }
        element.setInnerValue(val);
        siElement.addChildElement(element);
        return siElement;
    }

    /**
     * Constructor with value assignment
     *
     * @param value Value to assign
     */
    public PlainText(String value) {
        this.value = value;
    }

    /**
     * Determines whether the specified object is equal to the current object
     *
     * @param o the reference object with which to compare.
     * @return True if both objects are equal
     */
    @Override
    public final boolean equals(Object o) {
        if (!(o instanceof PlainText plainText)) {
            return false;
        }

        return Objects.equals(value, plainText.value);
    }

    /**
     * Gets the hash code based on the value
     *
     * @return Hash code
     */
    @Override
    public int hashCode() {
        return Objects.hashCode(value);
    }
}
