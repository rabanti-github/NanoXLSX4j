package ch.rabanti.nanoxlsx4j.reader;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.lang.module.ModuleDescriptor;
import java.util.Set;
import java.util.stream.Collectors;

import org.junit.jupiter.api.Test;

/**
 * Checks the Reader module boundary. Reader unit tests live in this module's src/test/java. Tests using both facades
 * live in nanoxlsx4j-roundtrip-tests/src/test/java.
 */
class ModuleDescriptorTest {

    @Test
    void hasExpectedModuleBoundary() {
        Module module = getClass().getModule();
        Module coreModule = ModuleLayer.boot()
                .findModule("ch.rabanti.nanoxlsx4j.core")
                .orElseThrow();

        assertTrue(module.isNamed());
        assertEquals("ch.rabanti.nanoxlsx4j.reader", module.getName());
        assertTrue(module.canRead(coreModule));

        Set<String> requiredModules = requiredModules(module);
        assertTrue(requiredModules.contains("ch.rabanti.nanoxlsx4j.core"));
        assertFalse(requiredModules.contains("ch.rabanti.nanoxlsx4j.writer"));
        assertEquals(
                Set.of("ch.rabanti.nanoxlsx4j.reader"), module.getDescriptor().exports().stream()
                        .map(ModuleDescriptor.Exports::source)
                        .collect(Collectors.toUnmodifiableSet())
        );
        assertTrue(module.isExported(WorkbookReader.class.getPackageName()));
    }

    private static Set<String> requiredModules(Module module) {
        return module.getDescriptor().requires().stream()
                .map(ModuleDescriptor.Requires::name)
                .collect(Collectors.toUnmodifiableSet());
    }
}
