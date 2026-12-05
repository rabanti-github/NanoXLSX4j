/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.internal.interfaces;

import ch.rabanti.nanoxlsx4j.annotations.InternalApi;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlElement;

/**
 * Interface to represent complex text data that can be formatted somehow
 */
@InternalApi
public interface FormattableText {
    /**
     * Gets the main XML element of the formattable text
     */
    XmlElement GetXmlElement();
}
