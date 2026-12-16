package ch.rabanti.nanoxlsx4j.reader.plugins;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNotNull;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.lang.reflect.Method;
import java.nio.charset.StandardCharsets;
import java.util.Collection;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;

import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;
import ch.rabanti.nanoxlsx4j.registry.PluginProvider;

abstract class ReaderPluginTestSupport {
    private static final String THEME_PART = "xl/theme/theme1.xml";

    @BeforeEach
    void setup() throws ReflectiveOperationException {
        getClass().getModule().addExports(getClass().getPackageName(), PluginLoader.class.getModule());
        resetRegistry();
    }

    @AfterEach
    void resetRegistry() throws ReflectiveOperationException {
        Method reset = PluginLoader.class.getDeclaredMethod("resetForTesting");
        reset.setAccessible(true);
        reset.invoke(null);
    }

    @SafeVarargs
    static void initialize(Class<? extends PluginProvider>... providers) throws ReflectiveOperationException {
        Method initialize = PluginLoader.class.getDeclaredMethod("initializePluginsForTesting", Collection.class);
        initialize.setAccessible(true);
        assertEquals(true, initialize.invoke(null, List.of(providers)));
    }

    static InputStream openFixture(String filename) {
        InputStream input = ReaderPluginTestSupport.class.getResourceAsStream("/xlsx/" + filename);
        assertNotNull(input, filename);
        return input;
    }

    static byte[] writeArchive(Map<String, String> parts) throws IOException {
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        try (ZipOutputStream zip = new ZipOutputStream(output)) {
            for (Map.Entry<String, String> part : parts.entrySet()) {
                zip.putNextEntry(new ZipEntry(part.getKey()));
                zip.write(part.getValue().getBytes(StandardCharsets.UTF_8));
                zip.closeEntry();
            }
        }
        return output.toByteArray();
    }

    static void addTheme(Map<String, String> parts, String name) throws IOException {
        String themeXml = readFixture("phonetics.xlsx").get(THEME_PART);
        assertNotNull(themeXml);
        parts.put(THEME_PART, themeXml.replaceFirst("(<a:theme\\b[^>]*\\bname=\")[^\"]*\"", "$1" + name + "\""));
        parts.compute(
                "xl/_rels/workbook.xml.rels", (path, xml) -> xml.replace(
                        "</Relationships>",
                        "<Relationship Id=\"rIdTheme\" Type=\"http://schemas.openxmlformats" +
                                ".org/officeDocument/2006/relationships/theme\""
                                + " Target=\"/" + THEME_PART + "\"/></Relationships>"
                )
        );
        parts.compute(
                "[Content_Types].xml", (path, xml) -> xml.replace(
                        "</Types>",
                        "<Override PartName=\"/" + THEME_PART
                                + "\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/></Types>"
                )
        );
    }

    static Map<String, String> readFixture(String filename) throws IOException {
        Map<String, String> entries = new LinkedHashMap<>();
        try (InputStream input = openFixture(filename)) {
            try (ZipInputStream zip = new ZipInputStream(input)) {
                for (ZipEntry entry; (entry = zip.getNextEntry()) != null; ) {
                    if (!entry.isDirectory()) {
                        entries.put(entry.getName(), new String(zip.readAllBytes(), StandardCharsets.UTF_8));
                    }
                }
            }
        }
        return entries;
    }
}
