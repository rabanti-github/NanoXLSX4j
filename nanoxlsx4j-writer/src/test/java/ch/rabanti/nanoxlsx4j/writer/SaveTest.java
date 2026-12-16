package ch.rabanti.nanoxlsx4j.writer;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.IOException;
import java.io.OutputStream;
import java.net.URI;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.concurrent.CompletionException;
import java.util.zip.ZipFile;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.NullSource;
import org.junit.jupiter.params.provider.ValueSource;
import ch.rabanti.nanoxlsx4j.Workbook;

class SaveTest {
    @TempDir
    Path directory;

    @Test
    @DisplayName("Test of the save function (file System)")
    void saveTest1() throws IOException {
        Path filename = directory.resolve("workbook.xlsx");
        Workbook workbook = new Workbook(filename.toString(), "test");
        assertFalse(Files.exists(filename));
        WorkbookWriter.save(workbook);
        assertWorkbookFile(filename);
    }

    @ParameterizedTest
    @NullSource
    @ValueSource(
            strings = {
                    "?",
                    ""}
    )
    @DisplayName("Test of the failing save function (file System)")
    void saveFailTest(String filename) {
        Workbook workbook = new Workbook(invalidFilename(filename), "test");
        assertThrows(IOException.class, () -> WorkbookWriter.save(workbook));
    }

    @Test
    @DisplayName("Test of the saveAsync function (file system)")
    void saveAsyncTest() throws IOException {
        Path filename = directory.resolve("workbook.xlsx");
        Workbook workbook = new Workbook(filename.toString(), "test");
        assertFalse(Files.exists(filename));
        var operation = WorkbookWriter.saveAsync(workbook);
        workbook.setFilename(directory.resolve("changed.xlsx").toString());
        operation.join();
        assertWorkbookFile(filename);
        assertFalse(Files.exists(Path.of(workbook.getFilename())));
    }

    @ParameterizedTest
    @NullSource
    @ValueSource(
            strings = {
                    "?",
                    ""}
    )
    @DisplayName("Test of the failing saveAsync function (file System)")
    void saveAsyncFailTest(String filename) {
        Workbook workbook = new Workbook(invalidFilename(filename), "test");
        assertInstanceOf(
                IOException.class,
                assertThrows(CompletionException.class, () -> WorkbookWriter.saveAsync(workbook).join()).getCause()
        );
    }

    @Test
    @DisplayName("Test of the saveAs function (file System)")
    void saveAsTest() throws IOException {
        Path filename = directory.resolve("workbook.xlsx");
        Workbook workbook = new Workbook("original.xlsx", "test");
        assertFalse(Files.exists(filename));
        WorkbookWriter.saveAs(workbook, filename.toString());
        assertWorkbookFile(filename);
        Files.writeString(filename, "replace me");
        WorkbookWriter.saveAs(workbook, filename);
        assertWorkbookFile(filename);
        assertEquals("original.xlsx", workbook.getFilename());
    }

    @ParameterizedTest
    @NullSource
    @ValueSource(
            strings = {
                    "?",
                    ""}
    )
    @DisplayName("Test of the failing saveAs function (file System)")
    void saveAsFailTest(String filename) {
        Workbook workbook = new Workbook("original.xlsx", "test");
        if (filename == null) {
            assertThrows(NullPointerException.class, () -> WorkbookWriter.saveAs(workbook, (String) null));
        } else {
            assertThrows(IOException.class, () -> WorkbookWriter.saveAs(workbook, invalidFilename(filename)));
        }
        assertEquals("original.xlsx", workbook.getFilename());
    }

    @Test
    @DisplayName("Test of the saveAsAsync function (file System)")
    void saveAsAsyncTest() throws IOException {
        Path filename = directory.resolve("workbook.xlsx");
        Workbook workbook = new Workbook("original.xlsx", "test");
        assertFalse(Files.exists(filename));
        WorkbookWriter.saveAsAsync(workbook, filename.toString()).join();
        assertWorkbookFile(filename);
        WorkbookWriter.saveAsAsync(workbook, filename).join();
        assertWorkbookFile(filename);
        assertEquals("original.xlsx", workbook.getFilename());
    }

    @ParameterizedTest
    @NullSource
    @ValueSource(
            strings = {
                    "?",
                    ""}
    )
    @DisplayName("Test of the failing saveAsAsync function (file System)")
    void saveAsAsyncFailTest(String filename) {
        Workbook workbook = new Workbook("original.xlsx", "test");
        if (filename == null) {
            assertThrows(NullPointerException.class, () -> WorkbookWriter.saveAsAsync(workbook, (String) null));
        } else {
            assertInstanceOf(
                    IOException.class, assertThrows(
                            CompletionException.class,
                            () -> WorkbookWriter.saveAsAsync(workbook, invalidFilename(filename)).join()
                    ).getCause()
            );
        }
        assertEquals("original.xlsx", workbook.getFilename());
    }

    @Test
    @DisplayName("Test of the saveAsStream function with a closing stream")
    void saveAsStreamTest() throws IOException {
        Path filename = directory.resolve("workbook.xlsx");
        Workbook workbook = new Workbook("test");
        OutputStream stream = Files.newOutputStream(filename);
        assertEquals(0, Files.size(filename));
        WorkbookWriter.saveAsStream(workbook, stream);
        assertThrows(IOException.class, () -> stream.write(0));
        assertWorkbookFile(filename);
    }

    @Test
    @DisplayName("Test of the failing saveAsStream function with a already closed stream")
    void saveAsStreamFailTest() throws IOException {
        Workbook workbook = new Workbook("test");
        OutputStream stream = Files.newOutputStream(directory.resolve("workbook.xlsx"));
        stream.write(new byte[]{
                0,
                0,
                0,
                0});
        stream.close();
        assertThrows(IOException.class, () -> WorkbookWriter.saveAsStream(workbook, stream));
    }

    @Test
    @DisplayName("Test of the failing saveAsStream function with a null stream")
    void saveAsStreamFailTest2() {
        Workbook workbook = new Workbook("test");
        assertThrows(NullPointerException.class, () -> WorkbookWriter.saveAsStream(workbook, null));
    }

    @Test
    @DisplayName("Test of the saveAsStreamAsync function with a closing stream")
    void saveAsStreamAsyncTest() throws IOException {
        Path filename = directory.resolve("workbook.xlsx");
        Workbook workbook = new Workbook("test");
        OutputStream stream = Files.newOutputStream(filename);
        assertEquals(0, Files.size(filename));
        WorkbookWriter.saveAsStreamAsync(workbook, stream).join();
        assertThrows(IOException.class, () -> stream.write(0));
        assertWorkbookFile(filename);
    }

    @Test
    @DisplayName("Test of the failing saveAsStreamAsync function with a already closed stream")
    void saveAsStreamAsyncFailTest() throws IOException {
        Workbook workbook = new Workbook("test");
        OutputStream stream = Files.newOutputStream(directory.resolve("workbook.xlsx"));
        stream.write(new byte[]{
                0,
                0,
                0,
                0});
        stream.close();
        assertInstanceOf(
                IOException.class, assertThrows(
                        CompletionException.class,
                        () -> WorkbookWriter.saveAsStreamAsync(workbook, stream).join()
                ).getCause()
        );
    }

    @Test
    @DisplayName("Test of the failing saveAsStreamAsync function with a null stream")
    void saveAsStreamAsyncFailTest2() {
        Workbook workbook = new Workbook("test");
        assertThrows(NullPointerException.class, () -> WorkbookWriter.saveAsStreamAsync(workbook, null));
    }

    @ParameterizedTest
    @DisplayName("Test that successful stream saves honor the leaveOpen flag")
    @ValueSource(
            booleans = {
                    false,
                    true}
    )
    void saveAsStreamOwnershipTest(boolean leaveOpen) throws IOException {
        Workbook workbook = new Workbook("test");
        RecordingStream sync = new RecordingStream();
        WorkbookWriter.saveAsStream(workbook, sync, leaveOpen);
        assertEquals(leaveOpen ? 0 : 1, sync.closeCount);
        Path filename = directory.resolve("sync.xlsx");
        Files.write(filename, sync.toByteArray());
        assertWorkbookFile(filename);

        RecordingStream async = new RecordingStream();
        WorkbookWriter.saveAsStreamAsync(workbook, async, leaveOpen).join();
        assertEquals(leaveOpen ? 0 : 1, async.closeCount);
        Path asyncFilename = directory.resolve("async.xlsx");
        Files.write(asyncFilename, async.toByteArray());
        assertWorkbookFile(asyncFilename);
    }

    @ParameterizedTest
    @DisplayName("Test that failed stream saves honor the leaveOpen flag")
    @ValueSource(
            booleans = {
                    false,
                    true}
    )
    void saveAsStreamFailureOwnershipTest(boolean leaveOpen) {
        Workbook workbook = new Workbook("test");
        IOException writeFailure = new IOException("write failure");
        IOException closeFailure = new IOException("close failure");
        RecordingStream stream = new RecordingStream();
        OutputStream failingStream = new OutputStream() {
            @Override
            public void write(int value) throws IOException {
                throw writeFailure;
            }

            @Override
            public void close() throws IOException {
                stream.close();
                throw closeFailure;
            }
        };
        IOException failure = assertThrows(
                IOException.class,
                () -> WorkbookWriter.saveAsStream(workbook, failingStream, leaveOpen)
        );
        assertSame(writeFailure, failure.getCause());
        assertEquals(leaveOpen ? 0 : 1, stream.closeCount);
        if (!leaveOpen) {
            assertSame(closeFailure, failure.getSuppressed()[0]);
        }
    }

    @Test
    @DisplayName("Test of the getFilename and setFilename functions")
    void filenameTest() throws IOException {
        Path filename = directory.resolve("first.xlsx");
        Workbook workbook = new Workbook(filename.toString(), "test");
        assertEquals(filename.toString(), workbook.getFilename());
        WorkbookWriter.save(workbook);
        assertWorkbookFile(filename);

        filename = directory.resolve("second.xlsx");
        workbook.setFilename(filename.toString());
        WorkbookWriter.save(workbook);
        assertWorkbookFile(filename);
    }

    private String invalidFilename(String filename) {
        // '?' can be a filename on Unix. A missing parent makes the case portable.
        return "?".equals(filename)
                ? directory.resolve("missing") + File.separator + filename
                : filename;
    }

    @Test
    @DisplayName("Saving to a read-only runtime image reports a workbook path error")
    void saveToReadOnlyFileSystemTest() {
        Workbook workbook = new Workbook("sheet1");
        Path filename = Path.of(URI.create("jrt:/java.base/java/lang/Object.class"));

        IOException failure = assertThrows(IOException.class, () -> WorkbookWriter.saveAs(workbook, filename));

        assertTrue(failure.getMessage().startsWith("Could not open workbook path:"), failure::getMessage);
        assertInstanceOf(UnsupportedOperationException.class, failure.getCause());
    }

    @ParameterizedTest
    @DisplayName("ZIP cleanup preserves the write failure and suppresses a distinct cleanup failure")
    @CsvSource(
            {
                    "success, 0",
                    "same failure, 0",
                    "distinct failure, 1"}
    )
    void saveAsStreamZipCleanupFailureTest(String cleanupResult, int expectedSuppressedCount) {
        Workbook workbook = new Workbook("sheet1");
        IOException writeFailure = new IOException("ZIP write failed");
        IOException cleanupFailure = switch (cleanupResult) {
            case "success" -> null;
            case "same failure" -> writeFailure;
            case "distinct failure" -> new IOException("ZIP cleanup failed");
            default -> throw new IllegalArgumentException(cleanupResult);
        };
        var stream = new OutputStream() {
            private boolean firstWrite = true;
            private boolean flushed;

            @Override
            public void write(int value) throws IOException {
                if (firstWrite) {
                    firstWrite = false;
                    throw writeFailure;
                }
                if (cleanupFailure != null) {
                    throw cleanupFailure;
                }
            }

            @Override
            public void flush() {
                flushed = true;
            }
        };

        IOException failure = assertThrows(
                IOException.class,
                () -> WorkbookWriter.saveAsStream(workbook, stream, true)
        );

        assertSame(writeFailure, failure.getCause());
        Throwable[] suppressed = writeFailure.getSuppressed();
        assertEquals(expectedSuppressedCount, suppressed.length);
        if (expectedSuppressedCount > 0) {
            assertSame(cleanupFailure, suppressed[0]);
        }
        if (cleanupFailure == null) {
            assertTrue(stream.flushed);
        }
    }

    private static void assertWorkbookFile(Path filename) throws IOException {
        try (ZipFile zip = new ZipFile(filename.toFile())) {
            assertNotNull(zip.getEntry("[Content_Types].xml"));
            assertNotNull(zip.getEntry("_rels/.rels"));
            assertNotNull(zip.getEntry("xl/workbook.xml"));
            assertNotNull(zip.getEntry("xl/worksheets/sheet1.xml"));
        }
    }

    private static final class RecordingStream extends ByteArrayOutputStream {
        private int closeCount;

        @Override
        public void close() {
            closeCount++;
        }
    }
}
