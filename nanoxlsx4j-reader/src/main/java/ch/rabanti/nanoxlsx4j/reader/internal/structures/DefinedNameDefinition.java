/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.reader.internal.structures;

import ch.rabanti.nanoxlsx4j.DefinedName;

/**
 * Stages defined-name metadata until all worksheets are bound and {@link DefinedName} instances can be resolved.
 */
public class DefinedNameDefinition {

    private String name;
    private String reference;
    private Integer localSheetId;
    private String comment;

    /** Creates an empty defined-name definition. */
    public DefinedNameDefinition() {
    }

    /**
     * Gets the name of the defined name
     *
     * @return Name of the defined name
     */
    public String getName() {
        return name;
    }

    /**
     * Sets the name of the defined name
     *
     * @param name Name of the defined name
     */
    public void setName(String name) {
        this.name = name;
    }

    /**
     * Gets the Verbatim reference text
     *
     * @return Verbatim reference text
     */
    public String getReference() {
        return reference;
    }

    /**
     * Sets the Verbatim reference text
     *
     * @param reference Verbatim reference text
     */
    public void setReference(String reference) {
        this.reference = reference;
    }

    /**
     * Gets the optional local sheet index (zero-based, into the visible worksheet list). Null for workbook scope.
     *
     * @return Optional index
     */
    public Integer getLocalSheetId() {
        return localSheetId;
    }

    /**
     * Sets the optional local sheet index (zero-based, into the visible worksheet list). Null for workbook scope.
     *
     * @param localSheetId Optional index
     */
    public void setLocalSheetId(Integer localSheetId) {
        this.localSheetId = localSheetId;
    }

    /**
     * Gets the optional comment
     *
     * @return Optional comment
     */
    public String getComment() {
        return comment;
    }

    /**
     * Sets the optional comment
     *
     * @param comment Optional comment
     */
    public void setComment(String comment) {
        this.comment = comment;
    }

}
