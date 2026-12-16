/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import java.util.function.BiConsumer;

import ch.rabanti.nanoxlsx4j.exceptions.NotSupportedContentException;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginWriteProcessor;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.WriteContext;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;

/**
 * Checks possible compatibility issues before writing a workbook.
 *
 * <p>This processor must not be replaced by an external plug-in. It prevents Core features that are incompatible
 * with the default writer from entering the writing process. External plug-ins may contribute a
 * {@code PluginInlineWriteProcessor} registered for {@link PluginUUID#COMPATIBILITY_INLINE_PROCESSOR} to enable a
 * feature.</p>
 */
class CompatibilityProcessor implements PluginWriteProcessor {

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
        // Possible injected compatibility checks or changes, e.g. enabling a feature through a plug-in.
        // DO NOT MOVE THIS TO THE END.
        if (inlinePluginHandler != null) {
            inlinePluginHandler.accept(writeContext, PluginUUID.COMPATIBILITY_INLINE_PROCESSOR);
        }
        // -------------------------------------------
        checkExternalLinks();

        // TODO: Add further compatibility checks of the Core scope here when no plug-ins are loaded.
    }

    private void checkExternalLinks() {
        boolean externalLinksExist = writeContext.getWorkbook().getFeatures().containsExternalLink();
        if (externalLinksExist && !writeContext.ssFeaturePrepared(PluginUUID.WRITE_EXTERNAL_LINK_FEATURE)) {
            throw new NotSupportedContentException(
                    "The workbook contains external links in defined names or cell formulas, but no compatible writer "
                            + "plug-in is capable to write such links. Note: Consider adding the package "
                            + "NanoXLSX.Compatibility. ");
        }
    }
}
