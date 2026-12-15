package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import java.io.InputStream;
import java.util.Objects;

final class ReaderFixtures {
    private ReaderFixtures() {
    }

    static InputStream open(String filename) {
        return Objects.requireNonNull(ReaderFixtures.class.getResourceAsStream("/xlsx/" + filename), filename);
    }
}
