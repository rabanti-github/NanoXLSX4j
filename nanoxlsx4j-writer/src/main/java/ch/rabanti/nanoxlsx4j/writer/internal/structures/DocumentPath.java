/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.writer.internal.structures;

import ch.rabanti.nanoxlsx4j.annotations.InternalApi;

/**
 * Class to manage XML document paths
 *
 * <p>Remarks: This class is only for internal use. Use the high level API (e.g. class Workbook) to manipulate data and
 * create Excel files</p>
 */
@InternalApi
public class DocumentPath {

    private String filename;
    private String path;

    /**
     * Gets the file name of the document
     *
     * @return File name
     */
    public String getFilename() {
        return filename;
    }

    /**
     * Sets the file name of the document
     *
     * @param filename File name
     */
    void setFilename(String filename) {
        this.filename = filename;
    }

    /**
     * Gets the path of the document
     *
     * @return Document path
     */
    public String getPath() {
        return path;
    }

    /**
     * Sets the path of the document
     *
     * @param path Document path
     */
    void setPath(String path) {
        this.path = path;
    }

    /**
     * Constructor with defined file name and path
     *
     * @param filename File name of the document
     * @param path     Path of the document
     */
    public DocumentPath(String filename, String path) {
        this.filename = filename;
        this.path = path;
    }

    /**
     * Method to return the full path of the document
     *
     * @return Full path
     */
    public String getFullPath() {
        if (path.charAt(path.length() - 1) == '/' || path.charAt(path.length() - 1) == '\\') {
            return "/" + path.replace('\\', '/') + filename;
        }
        return "/" + path.replace('\\', '/') + "/" + filename;
    }

}
