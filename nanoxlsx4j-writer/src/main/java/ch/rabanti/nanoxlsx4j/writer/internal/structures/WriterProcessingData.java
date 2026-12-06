/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.writer.internal.structures;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.styles.StyleManager;
import ch.rabanti.nanoxlsx4j.styles.StyleRepository;

/**
 * Class for data that is used in processors
 */
public class WriterProcessingData implements ch.rabanti.nanoxlsx4j.internal.interfaces.writer.WriterProcessingData {

    private StyleManager styleManager;
    private StyleRepository styleRepository;

    /**
     * Gets the StyleManager instance, that can be accessed during the write preparation
     *
     * @return StyleManager instance
     */
    @Override
    public StyleManager getStyleManager() {
        return styleManager;
    }

    /**
     * Sets the StyleManager instance, that can be accessed during the write preparation
     *
     * @param styleManager StyleManager instance
     */
    @Override
    public void setStyleManager(StyleManager styleManager) {
        this.styleManager = styleManager;
    }

    /**
     * Gets the StyleRepository instance, that can be accessed during the write preparation
     *
     * @return StyleRepository instance
     */
    @Override
    public StyleRepository getStyleRepository() {
        return styleRepository;
    }

    /**
     * Sets the StyleRepository instance, that can be accessed during the write preparation
     *
     * @param styleRepository StyleRepository instance
     */
    @Override
    public void setStyleRepository(StyleRepository styleRepository) {
        this.styleRepository = styleRepository;
    }

    /**
     * Constructor with parameters
     *
     * @param workbook        Workbook for the writing process
     * @param styleRepository Style repository for the writing process
     */
    public WriterProcessingData(Workbook workbook, StyleRepository styleRepository) {
        this.styleRepository = styleRepository;
        this.styleManager = StyleManager.getManagedStyles(workbook);
    }
}
