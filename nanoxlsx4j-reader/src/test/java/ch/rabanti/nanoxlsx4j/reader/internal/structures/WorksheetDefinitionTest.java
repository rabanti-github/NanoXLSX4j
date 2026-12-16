package ch.rabanti.nanoxlsx4j.reader.internal.structures;

import static org.junit.jupiter.api.Assertions.assertEquals;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;

class WorksheetDefinitionTest {
    @Test
    @DisplayName("setWorksheetName updates the name returned by getWorksheetName")
    void worksheetNameGetSetTest() {
        WorksheetDefinition definition = new WorksheetDefinition(1, "sheet1", "rId1");

        definition.setWorksheetName("renamed");

        assertEquals("renamed", definition.getWorksheetName());
    }

    @Test
    @DisplayName("setSheetId updates the ID returned by getSheetId")
    void sheetIdGetSetTest() {
        WorksheetDefinition definition = new WorksheetDefinition(1, "sheet1", "rId1");

        definition.setSheetId(2);

        assertEquals(2, definition.getSheetId());
    }

    @Test
    @DisplayName("setRelId updates the relationship ID returned by getRelId")
    void relIdGetSetTest() {
        WorksheetDefinition definition = new WorksheetDefinition(1, "sheet1", "rId1");

        definition.setRelId("rId2");

        assertEquals("rId2", definition.getRelId());
    }
}
