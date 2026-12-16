/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import java.util.function.BiConsumer;

import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginWriteProcessor;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.WriteContext;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.styles.StyleManager;

/**
 * Checks and prepares a workbook before writing.
 */
@NanoXlsxPlugin(pluginUuid = PluginUUID.PREPARING_PROCESSOR)
class PreparingProcessor implements PluginWriteProcessor {

    private WriteContext writeContext;
    private BiConsumer<WriteContext, String> inlinePluginHandler;

    @Override
    public WriteContext getWriteContext() {
        return writeContext;
    }

    @Override
    public void setWriteContext(WriteContext writeContext) {
        this.writeContext = writeContext;
    }

    @Override
    public BiConsumer<WriteContext, String> getInlinePluginHandler() {
        return inlinePluginHandler;
    }

    @Override
    public void setInlinePluginHandler(BiConsumer<WriteContext, String> inlinePluginHandler) {
        this.inlinePluginHandler = inlinePluginHandler;
    }

    @Override
    public void init(WriteContext context, BiConsumer<WriteContext, String> inlinePluginHandler) {
        writeContext = context;
        this.inlinePluginHandler = inlinePluginHandler;
    }

    @Override
    public void execute() {
        writeContext.getWorkbook().resolveMergedCells();
        writeContext.getWriterProcessingData().setStyleManager(
                StyleManager.getManagedStyles(writeContext.getWorkbook()));

        if (inlinePluginHandler != null) {
            inlinePluginHandler.accept(writeContext, PluginUUID.PREPARING_INLINE_PROCESSOR);
        }
    }
}
