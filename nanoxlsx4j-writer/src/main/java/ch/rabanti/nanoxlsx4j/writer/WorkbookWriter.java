/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.writer;

import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.Path;
import java.util.Objects;
import java.util.concurrent.CompletableFuture;
import java.util.concurrent.CompletionException;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.writer.internal.writers.XlsxWriter;

/**
 * Writes in-memory workbooks as XLSX files or streams.
 *
 * <p>Async methods report I/O failures as exceptional completion with an {@link IOException}
 * cause. Keep the workbook and any destination stream available until the future completes.</p>
 */
public final class WorkbookWriter {
    private WorkbookWriter() {
    }

    /**
     * Saves a workbook to its configured filename.
     *
     * @param workbook workbook to save
     * @throws IOException if the filename is missing or the workbook cannot be written
     */
    public static void save(Workbook workbook) throws IOException {
        String filename = Objects.requireNonNull(workbook, "workbook").getFilename();
        new XlsxWriter(workbook).save(filename);
    }

    /**
     * Saves a workbook asynchronously using the filename configured at invocation.
     *
     * @param workbook workbook to save
     * @return future for the save operation
     */
    public static CompletableFuture<Void> saveAsync(Workbook workbook) {
        String filename = Objects.requireNonNull(workbook, "workbook").getFilename();
        return runAsync(() -> new XlsxWriter(workbook).save(filename));
    }

    /**
     * Saves a workbook to a filename while preserving its configured filename.
     *
     * @param workbook workbook to save
     * @param filename destination filename
     * @throws IOException if the workbook cannot be written
     */
    public static void saveAs(Workbook workbook, String filename) throws IOException {
        new XlsxWriter(workbook).save(Objects.requireNonNull(filename, "filename"));
    }

    /**
     * Saves a workbook to a path while preserving its configured filename.
     *
     * @param workbook workbook to save
     * @param path     destination path
     * @throws IOException if the workbook cannot be written
     */
    public static void saveAs(Workbook workbook, Path path) throws IOException {
        new XlsxWriter(workbook).save(Objects.requireNonNull(path, "path"));
    }

    /**
     * Saves a workbook asynchronously to a filename while preserving its configured filename.
     *
     * @param workbook workbook to save
     * @param filename destination filename
     * @return future for the save operation
     */
    public static CompletableFuture<Void> saveAsAsync(Workbook workbook, String filename) {
        Objects.requireNonNull(workbook, "workbook");
        Objects.requireNonNull(filename, "filename");
        return runAsync(() -> saveAs(workbook, filename));
    }

    /**
     * Saves a workbook asynchronously to a path while preserving its configured filename.
     *
     * @param workbook workbook to save
     * @param path     destination path
     * @return future for the save operation
     */
    public static CompletableFuture<Void> saveAsAsync(Workbook workbook, Path path) {
        Objects.requireNonNull(workbook, "workbook");
        Objects.requireNonNull(path, "path");
        return runAsync(() -> saveAs(workbook, path));
    }

    /**
     * Saves a workbook to a stream and closes it on success or failure.
     *
     * @param workbook workbook to save
     * @param stream   destination stream
     * @throws IOException if the workbook cannot be written
     */
    public static void saveAsStream(Workbook workbook, OutputStream stream) throws IOException {
        saveAsStream(workbook, stream, false);
    }

    /**
     * Saves a workbook to a stream with explicit ownership.
     *
     * @param workbook  workbook to save
     * @param stream    destination stream
     * @param leaveOpen whether the caller retains ownership of the stream
     * @throws IOException if the workbook cannot be written
     */
    public static void saveAsStream(Workbook workbook, OutputStream stream, boolean leaveOpen) throws IOException {
        new XlsxWriter(workbook).saveAsStream(Objects.requireNonNull(stream, "stream"), leaveOpen);
    }

    /**
     * Saves a workbook asynchronously to a stream and closes it on success or failure.
     *
     * @param workbook workbook to save
     * @param stream   destination stream
     * @return future for the save operation
     */
    public static CompletableFuture<Void> saveAsStreamAsync(Workbook workbook, OutputStream stream) {
        return saveAsStreamAsync(workbook, stream, false);
    }

    /**
     * Saves a workbook asynchronously to a stream with explicit ownership.
     *
     * @param workbook  workbook to save
     * @param stream    destination stream
     * @param leaveOpen whether the caller retains ownership of the stream
     * @return future for the save operation
     */
    public static CompletableFuture<Void> saveAsStreamAsync(Workbook workbook, OutputStream stream, boolean leaveOpen) {
        Objects.requireNonNull(workbook, "workbook");
        Objects.requireNonNull(stream, "stream");
        return runAsync(() -> saveAsStream(workbook, stream, leaveOpen));
    }

    private static CompletableFuture<Void> runAsync(WriteOperation operation) {
        return CompletableFuture.runAsync(() -> {
            try {
                operation.write();
            } catch (IOException exception) {
                throw new CompletionException(exception);
            }
        });
    }

    @FunctionalInterface
    private interface WriteOperation {
        void write() throws IOException;
    }
}
