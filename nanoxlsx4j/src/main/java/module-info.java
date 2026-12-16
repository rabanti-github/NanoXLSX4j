/** Makes the NanoXLSX4j workbook model, reader, and writer available together. */
module ch.rabanti.nanoxlsx4j {
    requires transitive ch.rabanti.nanoxlsx4j.core;
    requires transitive ch.rabanti.nanoxlsx4j.reader;
    requires transitive ch.rabanti.nanoxlsx4j.writer;
}
