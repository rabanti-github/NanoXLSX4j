/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.writer.internal.structures;

import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import ch.rabanti.nanoxlsx4j.internal.interfaces.FormattableText;
import ch.rabanti.nanoxlsx4j.internal.interfaces.SortableMap;

/**
 * Class to manage key value pairs (string / string). The entries are in the order how they were added
 *
 * <p>Remarks: This class is only for internal use. Use the high level API (e.g. class Workbook) to manipulate data and
 * create Excel files</p>
 */
public class SortedMap implements SortableMap {

    private int size;
    private final List<String> indexEntries;
    private final Map<FormattableText, Integer> index;
    private final List<FormattableText> keys;

    /**
     * Number of map entries
     */
    @Override
    public int size() {
        return size;
    }

    /**
     * Gets the keys of the map as Iterable
     *
     * @return Iterable of keys
     */
    public Iterable<FormattableText> getKeys() {
        return keys;
    }

    /**
     * Default constructor
     */
    public SortedMap() {
        keys = new ArrayList<>();
        indexEntries = new ArrayList<>();
        index = new HashMap<>();
        size = 0;
    }

    /**
     * Method to add a key value pair (IFormattableText as key and its index in the worksheet as value)
     *
     * @param text           Text (Key) as string
     * @param referenceIndex Reference index as string
     * @return Returns the resolved string (either added or returned from an existing entry) of the reference index
     */
    @Override
    public String add(FormattableText text, String referenceIndex) {
        if (index.containsKey(text)) {
            return indexEntries.get(index.get(text));
        }
        index.put(text, size);
        size++;
        keys.add(text);
        indexEntries.add(referenceIndex);
        return referenceIndex;
    }
}
