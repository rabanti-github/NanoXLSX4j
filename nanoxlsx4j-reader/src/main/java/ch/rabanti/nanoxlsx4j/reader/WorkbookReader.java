/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.reader;

import java.io.IOException;
import java.io.InputStream;
import java.io.UncheckedIOException;
import java.util.Objects;
import java.util.concurrent.CompletableFuture;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.reader.internal.readers.XlsxReader;

/** Loads XLSX workbooks from files or streams. */
public final class WorkbookReader {

    private WorkbookReader() {
    }

    /**
     * Loads an XLSX file using the default reader options.
     *
     * @param filename path to the XLSX file
     * @return loaded workbook with its filename set
     * @throws IOException if the workbook cannot be read
     */
    public static Workbook load(String filename) throws IOException {
        return load(filename, null);
    }

    /**
     * Loads an XLSX file using the supplied reader options.
     *
     * @param filename path to the XLSX file
     * @param options reader options, or {@code null} for defaults
     * @return loaded workbook with its filename set
     * @throws IOException if the workbook cannot be read
     */
    public static Workbook load(String filename, ReaderOptions options) throws IOException {
        return XlsxReader.load(Objects.requireNonNull(filename, "filename"), options);
    }

    /**
     * Loads an XLSX stream using the default reader options. The reader closes the stream on success or failure.
     *
     * @param stream stream containing the XLSX archive
     * @return loaded workbook
     * @throws IOException if the workbook cannot be read
     */
    public static Workbook load(InputStream stream) throws IOException {
        return load(stream, null);
    }

    /**
     * Loads an XLSX stream using the supplied reader options. The reader closes the stream on success or failure.
     *
     * @param stream stream containing the XLSX archive
     * @param options reader options, or {@code null} for defaults
     * @return loaded workbook
     * @throws IOException if the workbook cannot be read
     */
    public static Workbook load(InputStream stream, ReaderOptions options) throws IOException {
        return XlsxReader.load(Objects.requireNonNull(stream, "stream"), options);
    }

    /**
     * Loads an XLSX file asynchronously using the default reader options.
     *
     * @param filename path to the XLSX file
     * @return future for the loaded workbook
     */
    public static CompletableFuture<Workbook> loadAsync(String filename) {
        return loadAsync(filename, null);
    }

    /**
     * Loads an XLSX file asynchronously.
     *
     * @param filename path to the XLSX file
     * @param options reader options, or {@code null} for defaults
     * @return future for the workbook with its filename set, or an exceptional result with
     *         {@link UncheckedIOException} for an I/O failure
     */
    public static CompletableFuture<Workbook> loadAsync(String filename, ReaderOptions options) {
        return XlsxReader.loadAsync(Objects.requireNonNull(filename, "filename"), options);
    }

    /**
     * Loads an XLSX stream asynchronously using the default reader options. The reader takes ownership of the stream.
     *
     * @param stream stream containing the XLSX archive
     * @return future for the loaded workbook
     */
    public static CompletableFuture<Workbook> loadAsync(InputStream stream) {
        return loadAsync(stream, null);
    }

    /**
     * Loads an XLSX stream asynchronously. The reader takes ownership and closes the stream when loading finishes.
     *
     * @param stream stream containing the XLSX archive
     * @param options reader options, or {@code null} for defaults
     * @return future for the workbook, or an exceptional result with {@link UncheckedIOException} for an I/O failure
     */
    public static CompletableFuture<Workbook> loadAsync(InputStream stream, ReaderOptions options) {
        return XlsxReader.loadAsync(Objects.requireNonNull(stream, "stream"), options);
    }
}
