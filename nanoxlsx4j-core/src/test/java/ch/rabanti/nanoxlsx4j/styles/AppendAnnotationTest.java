/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */
package ch.rabanti.nanoxlsx4j.styles;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.lang.annotation.Annotation;
import java.lang.reflect.Field;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.exceptions.StyleException;

class AppendAnnotationTest {

    @ParameterizedTest
    @DisplayName("Test of the AppendAttribute, applied to a dummy class")
    @CsvSource(
            {
                    "appendProperty, true, false, false",
                    "appendPropertyNonIgnore, true, false, false",
                    "ignoreProperty, true, true, false",
                    "nestedProperty, true, false, true",
                    "nonNestedProperty, true, false, false",
                    "undefinedProperty, false, false, false"
            }
    )
    void appendAttributeTest1(
            String propertyName, boolean expectedAttribute, boolean expectedIgnore,
            boolean expectedNested
    ) {
        Field[] fields = DummyClass.class.getDeclaredFields();
        boolean propertyFound = false;
        for (Field field : fields) {
            if (field.getName().equals(propertyName)) {
                Annotation[] annotations = field.getAnnotations();
                boolean attributeFound = false;
                for (Annotation annotation : annotations) {
                    if (annotation instanceof AppendAnnotation appendAnnotation) {
                        assertTrue(expectedAttribute);
                        assertEquals(expectedIgnore, appendAnnotation.ignore());
                        assertEquals(expectedNested, appendAnnotation.nestedProperty());
                        attributeFound = true;
                    }
                }
                propertyFound = true;
                if (expectedAttribute) {
                    assertTrue(attributeFound);
                }
            }
        }
        if (expectedAttribute) {
            assertTrue(propertyFound);
        }
    }

    @Test
    @DisplayName("copyFields skips fields marked as ignored or nested")
    void copyFieldsSkipsIgnoredAndNestedPropertiesTest() {
        Style target = new Style("target");
        Font targetFont = target.getCurrentFont();
        Style source = new Style("source", 1, true);
        source.getCurrentFont().setBold(true);

        target.copyFields(source, new Style());

        assertEquals("target", target.getName());
        assertFalse(target.isInternalStyle());
        assertSame(targetFont, target.getCurrentFont());
        assertFalse(target.getCurrentFont().isBold());
    }

    @Test
    @DisplayName("copyFields wraps a missing reference field in StyleException")
    void copyFieldsWrapsMissingReferenceFieldTest() {
        Font target = new Font();
        Font source = new Font();
        Border reference = new Border();

        StyleException exception = assertThrows(StyleException.class, () -> target.copyFields(source, reference));

        assertTrue(exception.getMessage().startsWith("The field of the source object could not be copied"));
    }

    private static class DummyClass {

        @AppendAnnotation
        private int appendProperty;

        @AppendAnnotation(ignore = false)
        private int appendPropertyNonIgnore;

        @AppendAnnotation(ignore = true)
        private int ignoreProperty;

        @AppendAnnotation(nestedProperty = true)
        private int nestedProperty;

        @AppendAnnotation(nestedProperty = false)
        private int nonNestedProperty;

        private int undefinedProperty;
    }
}
