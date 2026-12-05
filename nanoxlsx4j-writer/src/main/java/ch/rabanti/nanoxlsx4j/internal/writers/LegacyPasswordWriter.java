/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.internal.writers;

import java.util.List;

import ch.rabanti.nanoxlsx4j.enums.PasswordType;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Password;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PasswordWriter;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginProvider;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlAttribute;

/**
 * Writes a legacy workbook or worksheet protection password hash.
 */
@NanoXlsxPlugin(pluginUuid = PluginUUID.PASSWORD_WRITER)
public class LegacyPasswordWriter implements PasswordWriter, PluginProvider {

    private PasswordType type;
    private String passwordHash;

    /**
     * Creates an uninitialized writer instance.
     */
    public LegacyPasswordWriter() {
    }

    /**
     * Creates a writer for the supplied target and hash.
     *
     * @param type Target type
     * @param hash Password hash
     */
    public LegacyPasswordWriter(PasswordType type, String hash) {
        this.type = type;
        passwordHash = hash;
    }

    @Override
    public PasswordType getType() {
        return type;
    }

    @Override
    public String getPasswordHash() {
        return passwordHash;
    }

    @Override
    public void setPasswordHash(String hash) {
        passwordHash = hash;
    }

    @Override
    public void init(PasswordType type, String passwordHash) {
        this.type = type;
        this.passwordHash = passwordHash;
    }

    /**
     * This operation is not applicable to a write-only password adapter.
     *
     * @throws UnsupportedOperationException always
     */
    @Override
    public void copyFrom(Password passwordInstance) {
        throw unsupportedOperation("copyFrom");
    }

    @Override
    public boolean passwordIsSet() {
        return passwordHash != null;
    }

    /**
     * This operation is not applicable to a write-only password adapter.
     *
     * @throws UnsupportedOperationException always
     */
    @Override
    public String getPassword() {
        throw unsupportedOperation("getPassword");
    }

    /**
     * This operation is not applicable to a write-only password adapter.
     *
     * @throws UnsupportedOperationException always
     */
    @Override
    public void setPassword(String plainText) {
        throw unsupportedOperation("setPassword");
    }

    /**
     * This operation is not applicable to a write-only password adapter.
     *
     * @throws UnsupportedOperationException always
     */
    @Override
    public void unsetPassword() {
        throw unsupportedOperation("unsetPassword");
    }

    @Override
    public Iterable<XmlAttribute> getAttributes() {
        String attributeName = type == PasswordType.WORKSHEET_PROTECTION
            ? "password"
            : "workbookPassword";
        return List.of(XmlAttribute.createAttribute(attributeName, passwordHash));
    }

    private static UnsupportedOperationException unsupportedOperation(String operation) {
        return new UnsupportedOperationException(
            operation + " is not supported by the write-only LegacyPasswordWriter");
    }
}
