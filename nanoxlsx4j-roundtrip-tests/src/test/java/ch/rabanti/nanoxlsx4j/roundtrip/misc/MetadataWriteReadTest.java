package ch.rabanti.nanoxlsx4j.roundtrip.misc;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;

import java.io.IOException;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import ch.rabanti.nanoxlsx4j.Metadata;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;

class MetadataWriteReadTest {
    @Test
    @DisplayName("Test of the 'getApplication' and 'setApplication' functions when writing and reading a workbook")
    void readApplicationTest() throws IOException {
        Workbook workbook = new Workbook();
        workbook.getWorkbookMetadata().setApplication("testApp");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals("testApp", givenWorkbook.getWorkbookMetadata().getApplication());
    }

    @Test
    @DisplayName("Test of the 'getApplicationVersion' and 'setApplicationVersion' functions when writing and reading " +
            "a workbook")
    void readApplicationVersionTest() throws IOException {
        Workbook workbook = new Workbook();
        workbook.getWorkbookMetadata().setApplicationVersion("3.456");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals("3.456", givenWorkbook.getWorkbookMetadata().getApplicationVersion());
    }

    @Test
    @DisplayName("Test of the 'getCategory' and 'setCategory' functions when writing and reading a workbook")
    void readCategoryTest() throws IOException {
        Workbook workbook = new Workbook();
        workbook.getWorkbookMetadata().setCategory("cat1");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals("cat1", givenWorkbook.getWorkbookMetadata().getCategory());
    }

    @Test
    @DisplayName("Test of the 'getCompany' and 'setCompany' functions when writing and reading a workbook")
    void readCompanyTest() throws IOException {
        Workbook workbook = new Workbook();
        workbook.getWorkbookMetadata().setCompany("company1");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals("company1", givenWorkbook.getWorkbookMetadata().getCompany());
    }

    @Test
    @DisplayName("Test of the 'getContentStatus' and 'setContentStatus' functions when writing and reading a workbook")
    void readContentStatusTest() throws IOException {
        Workbook workbook = new Workbook();
        workbook.getWorkbookMetadata().setContentStatus("status1");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals("status1", givenWorkbook.getWorkbookMetadata().getContentStatus());
    }

    @Test
    @DisplayName("Test of the 'getCreator' and 'setCreator' functions when writing and reading a workbook")
    void readCreatorTest() throws IOException {
        Workbook workbook = new Workbook();
        workbook.getWorkbookMetadata().setCreator("creator1");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals("creator1", givenWorkbook.getWorkbookMetadata().getCreator());
    }

    @Test
    @DisplayName("Test of the 'getDescription' and 'setDescription' functions when writing and reading a workbook")
    void readDescriptionTest() throws IOException {
        Workbook workbook = new Workbook();
        workbook.getWorkbookMetadata().setDescription("description1");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals("description1", givenWorkbook.getWorkbookMetadata().getDescription());
    }

    @Test
    @DisplayName("Test of the 'getHyperlinkBase' and 'setHyperlinkBase' functions when writing and reading a workbook")
    void readHyperlinkBaseTest() throws IOException {
        Workbook workbook = new Workbook();
        workbook.getWorkbookMetadata().setHyperlinkBase("hyperlinkBase1");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals("hyperlinkBase1", givenWorkbook.getWorkbookMetadata().getHyperlinkBase());
    }

    @Test
    @DisplayName("Test of the 'getKeywords' and 'setKeywords' functions when writing and reading a workbook")
    void readKeywordsTest() throws IOException {
        Workbook workbook = new Workbook();
        workbook.getWorkbookMetadata().setKeywords("keyword1;keyword2");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals("keyword1;keyword2", givenWorkbook.getWorkbookMetadata().getKeywords());
    }

    @Test
    @DisplayName("Test of the 'getManager' and 'setManager' functions when writing and reading a workbook")
    void readManagerTest() throws IOException {
        Workbook workbook = new Workbook();
        workbook.getWorkbookMetadata().setManager("manager1");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals("manager1", givenWorkbook.getWorkbookMetadata().getManager());
    }

    @Test
    @DisplayName("Test of the 'getSubject' and 'setSubject' functions when writing and reading a workbook")
    void readSubjectTest() throws IOException {
        Workbook workbook = new Workbook();
        workbook.getWorkbookMetadata().setSubject("subject1");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals("subject1", givenWorkbook.getWorkbookMetadata().getSubject());
    }

    @Test
    @DisplayName("Test of the 'getTitle' and 'setTitle' functions when writing and reading a workbook")
    void readTitleTest() throws IOException {
        Workbook workbook = new Workbook();
        workbook.getWorkbookMetadata().setTitle("title1");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals("title1", givenWorkbook.getWorkbookMetadata().getTitle());
    }

    @Test
    @DisplayName("Test of writing and reading a workbook with a null workbook metadata object")
    void readNullTest() throws IOException {
        Workbook workbook = new Workbook();
        workbook.setWorkbookMetadata(null);
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertNotNull(givenWorkbook.getWorkbookMetadata());
        assertEquals(Metadata.DEFAULT_APPLICATION_NAME, givenWorkbook.getWorkbookMetadata().getApplication());
        assertEquals(Metadata.DEFAULT_APPLICATION_VERSION, givenWorkbook.getWorkbookMetadata().getApplicationVersion());
        assertNull(givenWorkbook.getWorkbookMetadata().getCreator());
        assertNull(givenWorkbook.getWorkbookMetadata().getTitle());
    }
}
