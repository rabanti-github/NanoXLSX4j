/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import java.util.List;

import ch.rabanti.nanoxlsx4j.DefinedName;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.enums.PasswordType;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Password;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.BaseWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PasswordWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginWriter;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.themes.Theme;
import ch.rabanti.nanoxlsx4j.utils.ParserUtils;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlElement;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlUtils;

/**
 * Generates the workbook XML part of an XLSX file.
 */
@NanoXlsxPlugin(pluginUuid = PluginUUID.WORKBOOK_WRITER)
class WorkbookWriter implements PluginWriter {

    private Workbook workbookModel;
    private XmlElement workbook;
    private PasswordWriter passwordWriter;

    @Override
    public Workbook getWorkbook() {
        return workbookModel;
    }

    @Override
    public void setWorkbook(Workbook workbook) {
        workbookModel = workbook;
    }

    @Override
    public XmlElement getProperties() {
        return workbook;
    }

    @Override
    public void init(BaseWriter baseWriter) {
        workbookModel = baseWriter.getWorkbook();
        Password passwordInstance = workbookModel.getWorkbookProtectionPassword();
        passwordWriter = WriterPluginHandler.resolvePlugin(
                PluginUUID.PASSWORD_WRITER, PasswordWriter.class, new LegacyPasswordWriter());
        passwordWriter.init(PasswordType.WORKBOOK_PROTECTION, passwordInstance.getPasswordHash());
    }

    @Override
    public void execute() {
        Workbook currentWorkbook = workbookModel;
        workbook = XmlElement.createElement("workbook");
        workbook.addDefaultXmlNameSpace("http://schemas.openxmlformats.org/spreadsheetml/2006/main");
        workbook.addNameSpaceAttribute(
                "r", "xmlns", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");

        XmlElement workbookProperties = workbook.addChildElement("workbookPr");
        if (currentWorkbook.getWorkbookTheme() != null) {
            workbookProperties.addAttribute("defaultThemeVersion", Theme.DEFAULT_THEME_VERSION);
            // TODO: Add further workbook properties here.
        }

        if (currentWorkbook.getSelectedWorksheet() > 0
                || currentWorkbook.isHidden()
                || hasPaneSplitting()) {
            XmlElement bookViews = workbook.addChildElement("bookViews");
            XmlElement workbookView = bookViews.addChildElement("workbookView");
            if (currentWorkbook.isHidden()) {
                workbookView.addAttribute("visibility", "hidden");
            } else {
                workbookView.addAttribute(
                        "activeTab", ParserUtils.toString(currentWorkbook.getSelectedWorksheet()));
            }
        }

        workbook.addChildElement(getWorkbookProtectionElement());
        XmlElement sheets = workbook.addChildElement("sheets");
        if (!currentWorkbook.getWorksheets().isEmpty()) {
            for (Worksheet worksheet : currentWorkbook.getWorksheets()) {
                XmlElement sheet = sheets.addChildElementWithAttribute(
                        "sheet", "id", "rId" + ParserUtils.toString(worksheet.getSheetId()), "", "r");
                sheet.addAttribute("sheetId", ParserUtils.toString(worksheet.getSheetId()));
                sheet.addAttribute("name", XmlUtils.sanitizeXmlValue(worksheet.getSheetName()));
                if (worksheet.isHidden()) {
                    sheet.addAttribute("state", "hidden");
                }
            }
        } else {
            // Fallback on an empty workbook.
            XmlElement sheet = sheets.addChildElementWithAttribute("sheet", "id", "rId1", "", "r");
            sheet.addAttribute("sheetId", "1");
            sheet.addAttribute("name", "sheet1");
        }

        workbook.addChildElement(getDefinedNamesElement());

        WriterPluginHandler.handleInlineQueuePlugins(
                workbook, workbookModel, PluginUUID.WORKBOOK_INLINE_WRITER);
    }

    private XmlElement getDefinedNamesElement() {
        List<DefinedName> names = workbookModel.getDefinedNames();
        if (names.isEmpty()) {
            return null;
        }

        XmlElement definedNames = XmlElement.createElement("definedNames");
        for (DefinedName item : names) {
            XmlElement definedName = definedNames.addChildElementWithValue(
                    "definedName", XmlUtils.sanitizeXmlValue(getDefinedNameText(item)));
            definedName.addAttribute("name", XmlUtils.sanitizeXmlValue(item.getName()));
            if (item.getLocalSheet() != null) {
                int index = workbookModel.getWorksheets().indexOf(item.getLocalSheet());
                if (index >= 0) {
                    definedName.addAttribute("localSheetId", ParserUtils.toString(index));
                }
            }
            if (!ParserUtils.isNullOrEmpty(item.getComment())) {
                definedName.addAttribute("comment", XmlUtils.sanitizeXmlValue(item.getComment()));
            }
        }
        return definedNames;
    }

    private static String getDefinedNameText(DefinedName definedName) {
        if ((definedName.getType() == DefinedName.NameType.CELL
                || definedName.getType() == DefinedName.NameType.RANGE)
                && definedName.getTargetWorksheet() != null) {
            String worksheetName = definedName.getTargetWorksheet().getSheetName().replace("'", "''");
            return "'" + worksheetName + "'!" + definedName.getTextValue();
        }
        if (definedName.getType() == DefinedName.NameType.CONSTANT
                && definedName.getValue() instanceof String stringValue) {
            return "\"" + stringValue.replace("\"", "\"\"") + "\"";
        }
        return definedName.getTextValue();
    }

    private XmlElement getWorkbookProtectionElement() {
        if (!workbookModel.isUseWorkbookProtection()) {
            return null;
        }

        XmlElement workbookProtection = XmlElement.createElement("workbookProtection");
        if (workbookModel.isLockWindowsIfProtected()) {
            workbookProtection.addAttribute("lockWindows", "1");
        }
        if (workbookModel.isLockStructureIfProtected()) {
            workbookProtection.addAttribute("lockStructure", "1");
        }
        if (passwordWriter.passwordIsSet()) {
            workbookProtection.addAttributes(passwordWriter.getAttributes());
        }
        return workbookProtection;
    }

    private boolean hasPaneSplitting() {
        for (Worksheet worksheet : workbookModel.getWorksheets()) {
            if (worksheet.getPaneSplitLeftWidth().isPresent()
                    || worksheet.getPaneSplitTopHeight().isPresent()
                    || worksheet.getPaneSplitAddress().isPresent()) {
                return true;
            }
        }
        return false;
    }
}
