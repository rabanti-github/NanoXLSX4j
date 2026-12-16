/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;

import ch.rabanti.nanoxlsx4j.Address;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.DefinedName;
import ch.rabanti.nanoxlsx4j.FormulaData;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Options;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReadProcessorHandler;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginReadProcessor;
import ch.rabanti.nanoxlsx4j.reader.internal.structures.DefinedNameDefinition;
import ch.rabanti.nanoxlsx4j.reader.internal.structures.WorksheetDefinition;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.styles.Style;

/** Performs finalizing tasks after all XLSX parts have been read. */
@NanoXlsxPlugin(pluginUuid = PluginUUID.FINALIZING_PROCESSOR)
class FinalizingProcessor implements PluginReadProcessor {

    private Workbook workbook;
    private Options options;
    private InlineReadProcessorHandler inlinePluginHandler;

    /** Creates a finalizing processor. */
    FinalizingProcessor() {
    }

    @Override
    public Workbook getWorkbook() {
        return workbook;
    }

    @Override
    public void setWorkbook(Workbook workbook) {
        this.workbook = workbook;
    }

    @Override
    public Options getOptions() {
        return options;
    }

    @Override
    public void setOptions(Options options) {
        this.options = options;
    }

    @Override
    public InlineReadProcessorHandler getInlinePluginHandler() {
        return inlinePluginHandler;
    }

    @Override
    public void setInlinePluginHandler(InlineReadProcessorHandler inlinePluginHandler) {
        this.inlinePluginHandler = inlinePluginHandler;
    }

    @Override
    public void init(
            Workbook workbook, Options readerOptions, InlineReadProcessorHandler inlinePluginHandler) {
        this.workbook = workbook;
        this.options = readerOptions;
        this.inlinePluginHandler = inlinePluginHandler;
    }

    @Override
    public void execute() {
        finalizeDefinedNames();
        if (inlinePluginHandler != null) {
            inlinePluginHandler.handle(
                    workbook, PluginUUID.FINALIZING_INLINE_PROCESSOR, options, null);
        }
    }

    private void finalizeDefinedNames() {
        List<WorksheetDefinition> worksheetDefinitions = workbook.getAuxiliaryData().getDataList(
                PluginUUID.WORKBOOK_READER,
                PluginUUID.WORKSHEET_DEFINITION_ENTITY,
                WorksheetDefinition.class
        );
        if (workbook.getWorksheets().size() < worksheetDefinitions.size()) {
            return;
        }
        List<DefinedNameDefinition> definitions = workbook.getAuxiliaryData().getDataList(
                PluginUUID.WORKBOOK_READER,
                PluginUUID.DEFINED_NAME_ENTITY,
                DefinedNameDefinition.class
        );
        for (DefinedNameDefinition definition : definitions) {
            Worksheet localSheet = null;
            Integer localSheetId = definition.getLocalSheetId();
            if (localSheetId != null
                    && localSheetId >= 0
                    && localSheetId < workbook.getWorksheets().size()) {
                localSheet = workbook.getWorksheets().get(localSheetId);
            }
            DefinedName resolved = DefinedName.resolveDefinedName(
                    definition.getName(), definition.getReference(), workbook, localSheet, definition.getComment());
            workbook.addDefinedName(resolved);
        }
        retagReferenceCells();
    }

    private void retagReferenceCells() {
        if (!workbook.getFeatures().containsDefinedName()) {
            return;
        }
        for (Worksheet worksheet : workbook.getWorksheets()) {
            Map<String, ReferenceCellSnapshot> referenceCells = new LinkedHashMap<>();
            for (Cell cell : worksheet.getCellValues()) {
                FormulaData formula = cell.getFormula();
                if (cell.getDataType() != Cell.CellType.FORMULA || formula == null) {
                    continue;
                }
                DefinedName definedName = workbook.getDefinedName(formula.getExpression(), worksheet);
                if (definedName == null) {
                    definedName = workbook.getDefinedName(formula.getExpression(), null);
                }
                if (definedName != null) {
                    referenceCells.put(
                            cell.getCellAddress(), new ReferenceCellSnapshot(
                                    definedName,
                                    cell.getCellStyle(),
                                    formula.getCachedValue(),
                                    formula.getCachedValueType()
                            )
                    );
                }
            }
            if (referenceCells.isEmpty()) {
                continue;
            }
            Set<String> processedAddresses = new HashSet<>();
            for (Map.Entry<String, ReferenceCellSnapshot> entry : referenceCells.entrySet()) {
                if (processedAddresses.contains(entry.getKey())) {
                    continue;
                }
                ReferenceCellSnapshot snapshot = entry.getValue();
                List<Address> addresses;
                if (snapshot.style() == null) {
                    addresses = worksheet.addCellReference(
                            snapshot.definedName(), entry.getKey(), snapshot.cachedValue());
                } else {
                    addresses = worksheet.addCellReference(
                            snapshot.definedName(), entry.getKey(), snapshot.style(), snapshot.cachedValue());
                }
                FormulaData restoredFormula = worksheet.getCells().get(entry.getKey()).getFormula();
                restoredFormula.setCachedValue(snapshot.cachedValue());
                restoredFormula.setCachedValueType(snapshot.cachedValueType());
                for (Address address : addresses) {
                    processedAddresses.add(address.toString());
                }
            }
        }
    }

    private record ReferenceCellSnapshot(
            DefinedName definedName,
            Style style,
            Object cachedValue,
            Cell.CellType cachedValueType
    ) {
    }
}
