package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;

import java.io.IOException;
import java.io.InputStream;
import java.nio.file.DirectoryNotEmptyException;
import java.nio.file.Files;
import java.nio.file.InvalidPathException;
import java.nio.file.Path;
import java.util.concurrent.ExecutionException;
import java.util.concurrent.TimeUnit;
import java.util.concurrent.atomic.AtomicInteger;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;
import ch.rabanti.nanoxlsx4j.exceptions.NotSupportedContentException;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;

class XlsxReaderTest {
    @Test
    @DisplayName("Loading without a file path or stream reports an I/O error")
    void loadWithoutSourceTest() {
        IOException failure = assertThrows(IOException.class, () -> XlsxReader.load("", null));

        assertEquals("No valid stream or file path was provided to open", failure.getMessage());
    }

    @Test
    @DisplayName("Loading an invalid file path preserves the path error as the cause")
    void loadInvalidPathTest() {
        IOException failure = assertThrows(IOException.class, () -> XlsxReader.load("invalid\0.xlsx", null));

        assertInstanceOf(InvalidPathException.class, failure.getCause());
    }

    @Test
    @DisplayName("A failure while copying a stream preserves the read error and closes the source")
    void streamCopyFailureTest() {
        IOException readFailure = new IOException("Input stream read failed");
        AtomicInteger closeCount = new AtomicInteger();
        InputStream source = new InputStream() {
            @Override
            public int read() throws IOException {
                throw readFailure;
            }

            @Override
            public void close() {
                closeCount.incrementAndGet();
            }
        };

        IOException failure = assertThrows(IOException.class, () -> XlsxReader.load(source, null));

        assertSame(readFailure, failure);
        assertEquals(1, closeCount.get());
    }

    @ParameterizedTest
    @ValueSource(
            booleans = {
                    true,
                    false}
    )
    @DisplayName("Asynchronous loading preserves a runtime exception or error and closes the source")
    void asyncLoadFailureTest(boolean throwError) {
        var runtimeFailure = new NotSupportedContentException("Unsupported input");
        var error = new AssertionError("Input stream failed");
        AtomicInteger closeCount = new AtomicInteger();
        InputStream source = new InputStream() {
            @Override
            public int read() {
                if (throwError) {
                    throw error;
                }
                throw runtimeFailure;
            }

            @Override
            public void close() {
                closeCount.incrementAndGet();
            }
        };

        var result = XlsxReader.loadAsync(source, null);
        ExecutionException failure = assertThrows(ExecutionException.class, () -> result.get(10, TimeUnit.SECONDS));

        assertSame(throwError ? error : runtimeFailure, failure.getCause());
        assertEquals(1, closeCount.get());
    }

    @Test
    @DisplayName("A failed archive cleanup is suppressed on the original read error")
    void deleteAfterFailureSuppressesCleanupErrorTest(@TempDir Path directory) throws Exception {
        Files.createFile(directory.resolve("entry"));
        IOException readFailure = new IOException("Input stream read failed");
        var deleteAfterFailure = XlsxReader.class.getDeclaredMethod("deleteAfterFailure", Path.class, Throwable.class);
        deleteAfterFailure.setAccessible(true);

        deleteAfterFailure.invoke(null, directory, readFailure);

        assertEquals(1, readFailure.getSuppressed().length);
        var cleanupFailure = assertInstanceOf(DirectoryNotEmptyException.class, readFailure.getSuppressed()[0]);
        assertEquals(directory.toString(), cleanupFailure.getFile());
    }

    @Test
    @DisplayName("Loading a file succeeds when the thread has no context class loader")
    void loadWithoutContextClassLoaderTest(@TempDir Path directory) throws IOException {
        Path file = directory.resolve("input.xlsx");
        try (InputStream fixture = getClass().getResourceAsStream("/xlsx/inline_shared_strings.xlsx")) {
            assertNotNull(fixture);
            Files.copy(fixture, file);
        }
        Thread thread = Thread.currentThread();
        ClassLoader previousClassLoader = thread.getContextClassLoader();
        thread.setContextClassLoader(null);
        try {
            var workbook = XlsxReader.load(file.toString(), null);

            assertEquals(1, workbook.getWorksheets().size());
            assertEquals(file.toString(), workbook.getFilename());
        } finally {
            thread.setContextClassLoader(previousClassLoader);
        }
    }

    @ParameterizedTest
    @ValueSource(
            booleans = {
                    true,
                    false}
    )
    @DisplayName("Closing an unread reader releases the source once even if closing fails")
    void closeUnreadStreamTest(boolean failOnClose) throws Exception {
        IOException closeFailure = new IOException("Input stream close failed");
        AtomicInteger closeCount = new AtomicInteger();
        InputStream source = new InputStream() {
            @Override
            public int read() {
                return -1;
            }

            @Override
            public void close() throws IOException {
                closeCount.incrementAndGet();
                if (failOnClose) {
                    throw closeFailure;
                }
            }
        };
        var constructor = XlsxReader.class.getDeclaredConstructor(InputStream.class, ReaderOptions.class);
        constructor.setAccessible(true);
        try (XlsxReader reader = constructor.newInstance(source, null)) {
            if (failOnClose) {
                assertSame(closeFailure, assertThrows(IOException.class, reader::close));
            } else {
                reader.close();
            }
        }
        assertEquals(1, closeCount.get());
    }
}
