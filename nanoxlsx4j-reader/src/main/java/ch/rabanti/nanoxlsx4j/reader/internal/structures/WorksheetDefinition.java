/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.reader.internal.structures;

/**
 * Class for worksheet metadata on import
 */
public class WorksheetDefinition {

    private String worksheetName;
    private boolean hidden;
    private int sheetId;
    private String relId;

    /**
     * Gets the worksheet name
     *
     * @return Worksheet name
     */
    public String getWorksheetName() {
        return worksheetName;
    }

    /**
     * Sets the worksheet name
     *
     * @param worksheetName Worksheet name
     */
    public void setWorksheetName(String worksheetName) {
        this.worksheetName = worksheetName;
    }

    /**
     * Gets the hidden state of the worksheet
     *
     * @return Hidden state of the worksheet
     */
    public boolean isHidden() {
        return hidden;
    }

    /**
     * Sets the hidden state of the worksheet
     *
     * @param hidden Hidden state of the worksheet
     */
    public void setHidden(boolean hidden) {
        this.hidden = hidden;
    }

    /**
     * Gets the internal worksheet ID
     *
     * @return Internal worksheet ID
     */
    public int getSheetId() {
        return sheetId;
    }

    /**
     * Sets the internal worksheet ID
     *
     * @param sheetId Internal worksheet ID
     */
    public void setSheetId(int sheetId) {
        this.sheetId = sheetId;
    }

    /**
     * Gets the reference ID
     *
     * @return Reference ID
     */
    public String getRelId() {
        return relId;
    }

    /**
     * Sets the reference ID
     *
     * @param relId Reference ID
     */
    public void setRelId(String relId) {
        this.relId = relId;
    }

    /**
     * Default constructor with parameters
     *
     * @param id    Internal ID
     * @param name  Worksheet name
     * @param relId Relation ID
     */
    public WorksheetDefinition(int id, String name, String relId) {
        this.sheetId = id;
        this.worksheetName = name;
        this.relId = relId;
    }
}
