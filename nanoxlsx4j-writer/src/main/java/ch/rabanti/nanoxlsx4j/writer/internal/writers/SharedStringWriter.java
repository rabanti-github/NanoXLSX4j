/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.interfaces.FormattableText;
import ch.rabanti.nanoxlsx4j.internal.interfaces.SortableMap;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.BaseWriter;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.utils.ParserUtils;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlElement;
import ch.rabanti.nanoxlsx4j.writer.internal.structures.SortedMap;

/**
 * Generates the shared string table XML part of an XLSX file.
 */
@NanoXlsxPlugin(pluginUuid = PluginUUID.SHARED_STRINGS_WRITER)
class SharedStringWriter implements ch.rabanti.nanoxlsx4j.internal.interfaces.writer.SharedStringWriter {

    private Workbook workbook;
    private XmlElement sst;
    private SortedMap sharedStrings;
    private int sharedStringsTotalCount;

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
        return sst;
    }

    @Override
    public SortableMap getSharedStrings() {
        return sharedStrings;
    }

    @Override
    public int getSharedStringsTotalCount() {
        return sharedStringsTotalCount;
    }

    @Override
    public void setSharedStringsTotalCount(int sharedStringsTotalCount) {
        this.sharedStringsTotalCount = sharedStringsTotalCount;
    }

    @Override
    public void init(BaseWriter baseWriter) {
        workbook = baseWriter.getWorkbook();
        sharedStrings = new SortedMap();
        sharedStringsTotalCount = 0;
    }

    @Override
    public void execute() {
        sst = XmlElement.createElement("sst");
        sst.addDefaultXmlNameSpace("http://schemas.openxmlformats.org/spreadsheetml/2006/main");
        sst.addAttribute("count", ParserUtils.toString(sharedStringsTotalCount));
        sst.addAttribute("uniqueCount", ParserUtils.toString(sharedStrings.size()));
        for (FormattableText text : sharedStrings.getKeys()) {
            sst.addChildElement(text.GetXmlElement());
        }

        WriterPluginHandler.handleInlineQueuePlugins(
                sst, workbook, PluginUUID.SHARED_STRINGS_INLINE_WRITER);
    }
}
