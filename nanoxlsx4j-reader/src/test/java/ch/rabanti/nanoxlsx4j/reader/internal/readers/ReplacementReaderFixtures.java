package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.DocumentReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PasswordReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.SharedStringReader;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;

/** Gives replacement plug-in tests access to the package-private default readers. */
public final class ReplacementReaderFixtures {
    private ReplacementReaderFixtures() {
    }

    public static DocumentReader documentReader(String uuid) {
        return switch (uuid) {
            case PluginUUID.METADATA_APP_READER -> new MetadataAppReader();
            case PluginUUID.METADATA_CORE_READER -> new MetadataCoreReader();
            case PluginUUID.THEME_READER -> new ThemeReader();
            case PluginUUID.STYLE_READER -> new StyleReader();
            case PluginUUID.WORKBOOK_READER -> new WorkbookReader();
            default -> throw new IllegalArgumentException(uuid);
        };
    }

    public static SharedStringReader sharedStringsReader() {
        return new SharedStringsReader();
    }

    public static ch.rabanti.nanoxlsx4j.internal.interfaces.reader.WorksheetReader worksheetReader() {
        return new WorksheetReader();
    }

    public static PasswordReader passwordReader() {
        return new LegacyPasswordReader();
    }
}
