package ch.rabanti.nanoxlsx4j.writer.plugins;

import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.lang.reflect.Method;
import java.nio.charset.StandardCharsets;
import java.util.Collection;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;

import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;
import ch.rabanti.nanoxlsx4j.registry.PluginProvider;
import ch.rabanti.nanoxlsx4j.writer.WorkbookWriter;

abstract class WriterPluginTestSupport {
    @BeforeEach
    void setUpRegistry() throws ReflectiveOperationException {
        getClass().getModule().addExports(getClass().getPackageName(), PluginLoader.class.getModule());
        resetRegistry();
    }

    @AfterEach
    void resetRegistry() throws ReflectiveOperationException {
        Method reset = PluginLoader.class.getDeclaredMethod("resetForTesting");
        reset.setAccessible(true);
        reset.invoke(null);
    }

    <T extends PluginProvider> Class<? extends T> nestedPluginType(String name, Class<T> pluginType)
            throws ClassNotFoundException {
        return Class.forName(getClass().getName() + "$" + name).asSubclass(pluginType);
    }

    @SafeVarargs
    static void initialize(Class<? extends PluginProvider>... providers) throws ReflectiveOperationException {
        Method initialize = PluginLoader.class.getDeclaredMethod("initializePluginsForTesting", Collection.class);
        initialize.setAccessible(true);
        assertTrue((Boolean) initialize.invoke(null, List.of(providers)));
    }

    static byte[] saveWorkbook(Workbook workbook) throws IOException {
        ByteArrayOutputStream bytes = new ByteArrayOutputStream();
        WorkbookWriter.saveAsStream(workbook, bytes);
        return bytes.toByteArray();
    }

    static Map<String, String> readZipEntries(byte[] bytes) throws IOException {
        Map<String, String> entries = new LinkedHashMap<>();
        try (ZipInputStream zip = new ZipInputStream(new ByteArrayInputStream(bytes))) {
            for (ZipEntry entry; (entry = zip.getNextEntry()) != null; ) {
                entries.put(entry.getName(), new String(zip.readAllBytes(), StandardCharsets.UTF_8));
            }
        }
        return entries;
    }

    static void assertZipEntry(Map<String, String> entries, String path, String expectedValue) {
        String xml = entries.get(path);
        assertNotNull(xml, path);
        assertTrue(xml.contains(expectedValue), () -> path + " did not contain " + expectedValue);
    }
}
