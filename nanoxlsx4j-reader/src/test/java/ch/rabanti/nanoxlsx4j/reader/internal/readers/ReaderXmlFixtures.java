package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import java.io.ByteArrayInputStream;
import java.io.InputStream;
import java.io.StringReader;
import java.nio.charset.StandardCharsets;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;
import javax.xml.stream.util.StreamReaderDelegate;

import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlStreamUtils;

final class ReaderXmlFixtures {
    static final String SPREADSHEET_NAMESPACE = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private ReaderXmlFixtures() {
    }

    /** Creates an XML document that ends before the root element is closed. */
    static InputStream truncatedXml(String rootName, String namespace, String content) {
        String xml = "<%s xmlns=\"%s\">%s".formatted(rootName, namespace, content);
        return new ByteArrayInputStream(xml.getBytes(StandardCharsets.UTF_8));
    }

    /** Simulates a cursor that reports exhaustion after the specified closing tag. */
    static XMLStreamReader cursorExhaustedAfterEndElement(String xml, String elementName) throws XMLStreamException {
        XMLStreamReader parser = XmlStreamUtils.createInputFactory().createXMLStreamReader(new StringReader(xml));
        return new StreamReaderDelegate(parser) {
            @Override
            public boolean hasNext() throws XMLStreamException {
                return !(isEndElement() && elementName.equals(getLocalName())) && super.hasNext();
            }
        };
    }
}
