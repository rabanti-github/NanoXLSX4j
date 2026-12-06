/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.UncheckedIOException;
import java.util.List;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Options;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginInlineReadProcessor;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginInlineReader;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;

/** Handles reader and processor in-line plug-ins. */
final class ReaderPluginHandler {

    private ReaderPluginHandler() {
        // Do not instantiate
    }

    /** Executes all in-line reader plug-ins registered for a queue. */
    static void handleInlineQueuePlugins(
            InputStream stream, Workbook workbook, String queueUuid, Options readerOptions, Integer index) {
        if (stream == null) {
            return;
        }
        List<PluginLoader.QueuePlugin<PluginInlineReader>> queuePlugins =
            PluginLoader.getQueuePlugins(queueUuid, PluginInlineReader.class);
        if (queuePlugins.isEmpty()) {
            return;
        }

        InputStream working = stream;
        ByteArrayInputStream owned = null;
        try {
            if (!stream.markSupported()) {
                owned = new ByteArrayInputStream(stream.readAllBytes());
                working = owned;
            }
            for (PluginLoader.QueuePlugin<PluginInlineReader> queuePlugin : queuePlugins) {
                working.reset();
                PluginInlineReader queueReader = queuePlugin.plugin();
                queueReader.init(working, workbook, readerOptions, index);
                queueReader.execute();
            }
        } catch (IOException exception) {
            throw new UncheckedIOException("The reader plug-in stream could not be rewound.", exception);
        } finally {
            if (owned != null) {
                try {
                    owned.close();
                } catch (IOException ignored) {
                    // ByteArrayInputStream.close() does not throw in practice.
                }
            }
        }
    }

    /** Executes all in-line read processors registered for a queue. */
    static void handleInlineQueueProcessorPlugins(
            Workbook workbook, String queueUuid, Options readerOptions, Integer index) {
        for (PluginLoader.QueuePlugin<PluginInlineReadProcessor> queuePlugin
                : PluginLoader.getQueuePlugins(queueUuid, PluginInlineReadProcessor.class)) {
            PluginInlineReadProcessor queueProcessor = queuePlugin.plugin();
            queueProcessor.init(workbook, readerOptions, index);
            queueProcessor.execute();
        }
    }

    /** Reopens the ZIP entry for each inline reader, including when the base reader consumed its stream. */
    record EntryReplay(ZipFile archive, ZipEntry entry) implements InlineReaderHandler {

        @Override
        public void handle(InputStream ignored, Workbook workbook, String queueUuid,
                           Options options, Integer index) {
            for (var queued : PluginLoader.getQueuePlugins(queueUuid, PluginInlineReader.class)) {
                try (InputStream input = archive.getInputStream(entry)) {
                    PluginInlineReader reader = queued.plugin();
                    reader.init(input, workbook, options, index);
                    reader.execute();
                } catch (IOException exception) {
                    throw new UncheckedIOException("Could not replay ZIP entry " + entry.getName(), exception);
                }
            }
        }
    }
}
