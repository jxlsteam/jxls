package org.jxls.area;

import java.util.ArrayList;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Set;

import org.jxls.command.Command;
import org.jxls.common.AreaListener;
import org.jxls.common.AreaRef;
import org.jxls.common.CellData;
import org.jxls.common.CellRange;
import org.jxls.common.CellRef;
import org.jxls.common.Context;
import org.jxls.common.Size;
import org.jxls.common.cellshift.AdjacentCellShiftStrategy;
import org.jxls.common.cellshift.CellShiftStrategy;
import org.jxls.common.cellshift.InnerCellShiftStrategy;
import org.jxls.formula.FormulaProcessor;
import org.jxls.logging.JxlsLogger;
import org.jxls.transform.Transformer;

/**
 * Core implementation of {@link Area} interface
 *
 * @author Leonid Vysochyn
 */
public class XlsArea implements Area {
    public static final XlsArea EMPTY_AREA = new XlsArea(new CellRef(null, 0, 0), Size.ZERO_SIZE);

    private List<CommandData> commandDataList = new ArrayList<>();
    private Transformer transformer;
    private Command parentCommand;
    private CellRange cellRange;  // range of cells in the area, with transformations
    private CellRef startCellRef;   // top left cell of the area (without transformations)
    private Size size; // size of the area, without transformations
    private List<AreaListener> areaListeners = new ArrayList<>();
    private boolean cellsCleared = false;
    private final CellShiftStrategy innerCellShiftStrategy = new InnerCellShiftStrategy();
    private final CellShiftStrategy adjacentCellShiftStrategy = new AdjacentCellShiftStrategy();

    public XlsArea(AreaRef areaRef, Transformer transformer) {
        CellRef startCell = areaRef.getFirstCellRef();
        CellRef endCell = areaRef.getLastCellRef();
        this.startCellRef = startCell;
        this.size = new Size(endCell.getCol() - startCell.getCol() + 1, endCell.getRow() - startCell.getRow() + 1);
        this.transformer = transformer;
    }

    public XlsArea(String areaRef, Transformer transformer) {
        this(new AreaRef(areaRef), transformer);
    }

    public XlsArea(CellRef startCell, CellRef endCell, Transformer transformer) {
        this(new AreaRef(startCell, endCell), transformer);
    }

    public XlsArea(CellRef startCellRef, Size size, List<CommandData> commandDataList, Transformer transformer) {
        this.startCellRef = startCellRef;
        this.size = size;
        this.commandDataList = commandDataList != null ? commandDataList : new ArrayList<>();
        this.transformer = transformer;
    }

    public XlsArea(CellRef startCellRef, Size size) {
        this(startCellRef, size, null, null);
    }

    public XlsArea(CellRef startCellRef, Size size, Transformer transformer) {
        this(startCellRef, size, null, transformer);
    }

    @Override
    public Command getParentCommand() {
        return parentCommand;
    }

    @Override
    public void setParentCommand(Command command) {
        this.parentCommand = command;
    }

    @Override
    public void addCommand(AreaRef areaRef, Command command) {
        AreaRef thisAreaRef = new AreaRef(startCellRef, size);
        if (!thisAreaRef.contains(areaRef)) {
            throw new IllegalArgumentException("Cannot add command '" + command.getName() + "' to area " + thisAreaRef + " at " + areaRef);
        }
        commandDataList.add(new CommandData(areaRef, command));
    }

    public void addCommand(String areaRef, Command command) {
        commandDataList.add(new CommandData(areaRef, command));
    }

    @Override
    public List<CommandData> getCommandDataList() {
        return commandDataList;
    }

    @Override
    public Transformer getTransformer() {
        return transformer;
    }

    public void setTransformer(Transformer transformer) {
        this.transformer = transformer;
    }

    private void excludeCells(CellRef startCellRef, Size size) {
        cellRange.excludeCells(
                startCellRef.getCol() - this.startCellRef.getCol(),
                startCellRef.getCol() - this.startCellRef.getCol() + size.getWidth() - 1,
                startCellRef.getRow() - this.startCellRef.getRow(),
                startCellRef.getRow() - this.startCellRef.getRow() + size.getHeight() - 1
        );
    }

    /**
     * Initialize cellRange to the area given by startCellRef and size.
     * Exclude cells that are locked by some commands.
     */
    private void createCellRange() {
        cellRange = new CellRange(startCellRef, size.getWidth(), size.getHeight());
        for (CommandData commandData : commandDataList) {
            CellRef startCellRef = commandData.getSourceStartCellRef();
            Size size = commandData.getSourceSize();
            if (Boolean.TRUE.equals(commandData.getCommand().getLockRange())) {
                excludeCells(startCellRef, size);
            }
        }
    }

    @Override
    public Size applyAt(CellRef cellRef, Context context) {
        if (this == XlsArea.EMPTY_AREA) {
            return Size.ZERO_SIZE;
        }
        JxlsLogger logger = transformer.getLogger();
        if (logger != null) {
            logger.debug("Applying XlsArea at " + cellRef);
        }
        fireBeforeApplyEvent(cellRef, context);
        createCellRange();
        AreaRef commandsArea = transformTopStaticArea(cellRef, context);
        int lastProcessedRow = -1;
        for (int i = 0; i < commandDataList.size(); i++) {
            lastProcessedRow = processCommand(commandDataList.get(i), i, cellRef, lastProcessedRow, context);
        }
        transformStaticCells(cellRef, context, commandsArea);
        fireAfterApplyEvent(cellRef, context);
        Size finalSize = new Size(cellRange.calculateWidth(), cellRange.calculateHeight());
        if (context.isUpdateCellDataArea()) {
            AreaRef newAreaRef = new AreaRef(cellRef, finalSize);
            updateCellDataFinalAreaForFormulaCells(newAreaRef);
        }
        for (CommandData commandData : commandDataList) {
            commandData.resetStartCellAndSize();
        }
        return finalSize;
    }

    /**
     * Process a single command in the area.
     *
     * @param commandData processed command
     * @param i position of processed Command in commandDataList
     * @param cellRef cell reference where the command must be applied (was passed to applyAt)
     * @param lastProcessedRow last row that was processed by previous commands
     * @param context
     * @return updated lastProcessedRow
     */
    private int processCommand(CommandData commandData, int i, CellRef cellRef, int lastProcessedRow, Context context) {
        cellRange.resetChangeMatrix();
        String shiftMode = commandData.getCommand().getShiftMode();
        CellShiftStrategy commandCellShiftStrategy = detectCellShiftStrategy(shiftMode);
        cellRange.setCellShiftStrategy(commandCellShiftStrategy);
        CellRef commandStartCellRef = commandData.getStartCellRef();
        Size commandInitialSize = commandData.getSize();
        int startCol = commandStartCellRef.getCol() - startCellRef.getCol();
        int startRow = commandStartCellRef.getRow() - startCellRef.getRow();
        if (startRow > lastProcessedRow) {
            transformStaticCells(cellRef, context, startRow, 0, startRow, startCol - 1);
            lastProcessedRow = startRow;
        }
        CellRef newCell = new CellRef(cellRef.getSheetName(), startRow + cellRef.getRow(), startCol + cellRef.getCol());
        Size commandNewSize = commandData.getCommand().applyAt(newCell, context);
        int widthChange = commandNewSize.getWidth() - commandInitialSize.getWidth();
        int heightChange = commandNewSize.getHeight() - commandInitialSize.getHeight();
        int endCol = startCol + commandInitialSize.getWidth() - 1;
        int endRow = startRow + commandInitialSize.getHeight() - 1;
        if (heightChange != 0) {
            processHeightChange(i, commandStartCellRef, startCol, endCol, endRow, heightChange);
        }
        if (widthChange != 0) {
            processWidthChange(i, commandStartCellRef, startRow, endRow, endCol, widthChange);
        }
        return lastProcessedRow;
    }

    /**
     * Process height change of the area, caused by a single command.
     * All arguments are 0-based and relative to this area.
     *
     * @param i position of processed Command in commandDataList
     * @param commandStartCellRef top-left cell of the command
     * @param startCol Start column of the command, relative to this area
     * @param endCol End column of command, relative to this area
     * @param endRow End row of command, relative to this area
     * @param heightChange Number of cells to shift. May be positive or negative.
     */
    private void processHeightChange(int i, CellRef commandStartCellRef, int startCol, int endCol, int endRow, int heightChange) {
        cellRange.shiftCellsWithColBlock(startCol, endCol, endRow, heightChange, true);
        Set<CommandData> commandsToShift = findCommandsForVerticalShift(
                commandDataList.subList(i + 1, commandDataList.size()), startCol, endCol, endRow, heightChange);
        for (CommandData commandDataToShift : commandsToShift) {
            
            int realHeightChange = heightChange > 0 ?
                Math.max(heightChange - commandDataToShift.getTmpMinBlankLines(), 0) :
                heightChange;
            commandDataToShift.setTmpMinBlankLines(0);
            
            CellRef commandDataStartCellRef = commandDataToShift.getStartCellRef();
            int relativeRow = commandDataStartCellRef.getRow() - startCellRef.getRow();
            int relativeStartCol = commandDataStartCellRef.getCol() - startCellRef.getCol();
            int relativeEndCol = relativeStartCol + commandDataToShift.getSize().getWidth() - 1;
            cellRange.shiftCellsWithColBlock(relativeStartCol, relativeEndCol,
                    relativeRow + commandDataToShift.getSize().getHeight() - 1, realHeightChange, false);
            commandDataToShift.setStartCellRef(new CellRef(commandStartCellRef.getSheetName(),
                    commandDataStartCellRef.getRow() + realHeightChange, commandDataStartCellRef.getCol()));
            commandDataToShift.addBlankLines(realHeightChange, startCol, endCol);
            if (realHeightChange < 0) {
                CellRef initialStartCellRef = commandDataToShift.getSourceStartCellRef();
                Size initialSize = commandDataToShift.getSourceSize();
                int initialStartRow = initialStartCellRef.getRow() - startCellRef.getRow();
                int initialEndRow = initialStartRow + initialSize.getHeight() - 1;
                int initialStartCol = initialStartCellRef.getCol() - startCellRef.getCol();
                int initialEndCol = initialStartCol + initialSize.getWidth() - 1;
                cellRange.clearCells(initialStartCol, initialEndCol, initialStartRow, initialEndRow);
            }
        }
    }

    /**
     * Process width change of the area, caused by a single command.
     *
     * @param i position of processed Command in commandDataList
     * @param commandStartCellRef top-left cell of the command
     * @param startRow Start row of the command, relative to this area
     * @param endRow End row of command, relative to this area
     * @param endCol End column of command, relative to this area
     * @param widthChange Number of cells to shift. May be positive or negative.
     */
    private void processWidthChange(int i, CellRef commandStartCellRef, int startRow, int endRow, int endCol, int widthChange) {
        cellRange.shiftCellsWithRowBlock(startRow, endRow, endCol, widthChange, true);
        Set<CommandData> commandsToShift = findCommandsForHorizontalShift(
                commandDataList.subList(i + 1, commandDataList.size()), startRow, endRow, endCol, widthChange);
        for (CommandData commandDataToShift : commandsToShift) {
            CellRef commandDataStartCellRef = commandDataToShift.getStartCellRef();
            int relativeCol = commandDataStartCellRef.getCol() - startCellRef.getCol();
            int relativeStartRow = commandDataStartCellRef.getRow() - startCellRef.getRow();
            int relativeEndRow = relativeStartRow + commandDataToShift.getSize().getHeight() - 1;
            cellRange.shiftCellsWithRowBlock(relativeStartRow, relativeEndRow,
                    relativeCol + commandDataToShift.getSize().getWidth() - 1, widthChange, false);
            commandDataToShift.setStartCellRef(new CellRef(commandStartCellRef.getSheetName(),
                    commandDataStartCellRef.getRow(), commandDataStartCellRef.getCol() + widthChange));
            if (widthChange < 0) {
                CellRef initialStartCellRef = commandDataToShift.getSourceStartCellRef();
                Size initialSize = commandDataToShift.getSourceSize();
                int initialStartRow = initialStartCellRef.getRow() - startCellRef.getRow();
                int initialEndRow = initialStartRow + initialSize.getHeight() - 1;
                int initialStartCol = initialStartCellRef.getCol() - startCellRef.getCol();
                int initialEndCol = initialStartCol + initialSize.getWidth() - 1;
                cellRange.clearCells(initialStartCol, initialEndCol, initialStartRow, initialEndRow);
            }
        }
    }

    /**
     * Apply transformer to all cells in range, then mark them as "transformed".
     * Fire before/after tranform events.
     */
    private void transformStaticCells(CellRef cellRef, Context context, AreaRef commandsArea) {
        int relativeStartRow = commandsArea.getFirstCellRef().getRow();
        int relativeStartCol = commandsArea.getFirstCellRef().getCol() + 1;
        if (transformer.isForwardOnly()) {
            relativeStartRow = commandsArea.getLastCellRef().getRow() + 1;
            relativeStartCol = 0;
        }
        transformStaticCells(cellRef, context, relativeStartRow, relativeStartCol, size.getHeight() - 1, size.getWidth() - 1);
    }

    private Set<CommandData> findCommandsForHorizontalShift(List<CommandData> commandList, int startRow, int endRow, int shiftingCol, int widthChange) {
        Set<CommandData> result = new LinkedHashSet<>(commandList.size());
        for (int i = 0, commandListSize = commandList.size(); i < commandListSize; i++) {
            CommandData commandData = commandList.get(i);
            if (result.contains(commandData)) continue; // Should be safe with default equals & hashcode (as references are not changing)

            CellRef commandDataStartCellRef = commandData.getStartCellRef();
            int relativeCol = commandDataStartCellRef.getCol() - startCellRef.getCol();
            int relativeStartRow = commandDataStartCellRef.getRow() - startCellRef.getRow();
            int relativeEndRow = relativeStartRow + commandData.getSize().getHeight() - 1;
            if (relativeCol > shiftingCol) {
                boolean isShiftingNeeded = false;
                if (widthChange > 0) {
                    if ((relativeStartRow >= startRow && relativeStartRow <= endRow)
                            || (relativeEndRow >= startRow && relativeEndRow <= endRow)
                            || (startRow >= relativeStartRow && startRow <= relativeEndRow)) {
                        isShiftingNeeded = true;
                    }
                } else {
                    if (relativeStartRow >= startRow && relativeEndRow <= endRow
                            && isNoHighCommandsInArea(commandList, shiftingCol + 1, relativeCol - 1, startRow, endRow)) {
                        isShiftingNeeded = true;
                    }
                }
                if (isShiftingNeeded) {
                    result.add(commandData);
                    Set<CommandData> dependentCommands = findCommandsForHorizontalShift(
                            commandList.subList(i + 1, commandList.size()),
                            relativeStartRow,
                            relativeEndRow,
                            relativeCol + commandData.getSize().getWidth() - 1,
                            widthChange);
                    result.addAll(dependentCommands);
                }
            }
        }
        return result;
    }

    /**
     * Search for "high" commands overlapping the area (startCol, endCol, startRow, endRow).<br/>
     * Return false if there exists a command whose columns are enterely in the area
     * and whose rows are party inside, partly outside.
     */
    private boolean isNoHighCommandsInArea(List<CommandData> commandList, int startCol, int endCol, int startRow, int endRow) {
        for (CommandData commandData : commandList) {
            CellRef commandDataStartCellRef = commandData.getStartCellRef();
            int relativeCol = commandDataStartCellRef.getCol() - startCellRef.getCol();
            int relativeEndCol = relativeCol + commandData.getSize().getWidth() - 1;
            int relativeStartRow = commandDataStartCellRef.getRow() - startCellRef.getRow();
            int relativeEndRow = relativeStartRow + commandData.getSize().getHeight() - 1;

            if (relativeCol >= startCol && relativeEndCol <= endCol
                    && ((relativeStartRow < startRow && relativeEndRow >= startRow) || (relativeEndRow > endRow && relativeStartRow <= endRow))) {
                return false;
            }
        }
        return true;
    }

    private Set<CommandData> findCommandsForVerticalShift(List<CommandData> commandList, int startCol, int endCol, int shiftingRow, int heightChange) {
        Set<CommandData> result = new LinkedHashSet<>(commandList.size());
        int commandListSize = commandList.size();
        for (int i = 0; i < commandListSize; i++) {
            CommandData commandData = commandList.get(i);
            if (result.contains(commandData)) continue; // Should be safe with default equals & hashcode (as references are not changing)

            CellRef commandDataStartCellRef = commandData.getStartCellRef();
            int relativeRow = commandDataStartCellRef.getRow() - startCellRef.getRow();
            int relativeStartCol = commandDataStartCellRef.getCol() - startCellRef.getCol();
            int relativeEndCol = relativeStartCol + commandData.getSize().getWidth() - 1;
            if (relativeRow > shiftingRow) {
                boolean isShiftingNeeded = false;
                if (heightChange > 0) {
                    if ((relativeStartCol >= startCol && relativeStartCol <= endCol)
                            || (relativeEndCol >= startCol && relativeEndCol <= endCol)
                            || (startCol >= relativeStartCol && startCol <= relativeEndCol)) {
                                
                        // check if already shifted by previous commands
                        int minBlankLines = commandData.calcMinBlankLines(Math.max(startCol, relativeStartCol), Math.min(endCol, relativeEndCol));
                        if (minBlankLines < heightChange) {
                            commandData.setTmpMinBlankLines(minBlankLines);
                            isShiftingNeeded = true;
                        }
                    }
                } else {
                    if (relativeStartCol >= startCol && relativeEndCol <= endCol && isNoWideCommandsInArea(commandList, startCol, endCol, shiftingRow + 1, relativeRow - 1)) {
                        isShiftingNeeded = true;
                    }
                }
                if (isShiftingNeeded) {
                    result.add(commandData);
                    Set<CommandData> dependentCommands = findCommandsForVerticalShift(
                            commandList.subList(i + 1, commandListSize),
                            relativeStartCol,
                            relativeEndCol,
                            relativeRow + commandData.getSize().getHeight() - 1,
                            heightChange);
                    result.addAll(dependentCommands);
                }
            }
        }
        return result;
    }

    /**
     * Search for "wide" commands overlapping the area (startCol, endCol, startRow, endRow).<br/>
     * Return false if there exists a command whose rows are enterely in the area
     * and whose columns are party inside, partly outside.
     */
    private boolean isNoWideCommandsInArea(List<CommandData> commandList, int startCol, int endCol, int startRow, int endRow) {
        for (CommandData commandData : commandList) {
            CellRef commandDataStartCellRef = commandData.getStartCellRef();
            int relativeRow = commandDataStartCellRef.getRow() - startCellRef.getRow();
            int relativeEndRow = relativeRow + commandData.getSize().getHeight() - 1;
            int relativeStartCol = commandDataStartCellRef.getCol() - startCellRef.getCol();
            int relativeEndCol = relativeStartCol + commandData.getSize().getWidth() - 1;
            if (relativeRow >= startRow && relativeEndRow <= endRow
                    && ((relativeStartCol < startCol && relativeEndCol >= startCol) || (relativeEndCol > endCol && relativeStartCol <= endCol))) {
                return false;
            }
        }
        return true;
    }

    private CellShiftStrategy detectCellShiftStrategy(String shiftMode) {
        if (Command.ADJACENT_SHIFT_MODE.equalsIgnoreCase(shiftMode)) {
            return adjacentCellShiftStrategy;
        } else {
            return innerCellShiftStrategy;
        }
    }

    private void updateCellDataFinalAreaForFormulaCells(AreaRef newAreaRef) {
        String sheetName = startCellRef.getSheetName();
        int offsetRow = startCellRef.getRow();
        int startCol = startCellRef.getCol();
        for (int col = 0; col < size.getWidth(); col++) {
            for (int row = 0; row < size.getHeight(); row++) {
                if (!cellRange.isExcluded(row, col)) {
                    CellRef srcCell = new CellRef(sheetName, offsetRow + row, startCol + col);
                    CellData cellData = transformer.getCellData(srcCell);
                    if (cellData != null && cellData.isFormulaCell()) {
                        cellData.addTargetParentAreaRef(newAreaRef);
                    }
                }
            }
        }
    }

    /**
     * Apply trasformer to all cells in the upper part of the area, above all its
     * commands.
     *
     * @return an area contained within one of the upper-left-most and one of the
     *         lower-most corners
     *         (is this correct? I suspect this was not the intended result)
     */
    private AreaRef transformTopStaticArea(CellRef cellRef, Context context) {
        CellRef topLeftCommandCell = findRelativeTopCommandCellRef();
        CellRef bottomRightCommandCell = findRelativeBottomCommandCellRef();
        int topStaticAreaLastRow = topLeftCommandCell.getRow() - 1;
        for (int col = 0; col < size.getWidth(); col++) {
            for (int row = 0; row <= topStaticAreaLastRow; row++) {
                transformStaticCell(cellRef, context, row, col);
            }
        }

        if (parentCommand == null) {
            updateRowHeights(cellRef, 0, topStaticAreaLastRow);
        }
        return new AreaRef(topLeftCommandCell, bottomRightCommandCell);
    }

    /**
     * Apply transformer to a single cell, then mark it as "transformed".
     * Fire before/after tranform events.
     */
    private void transformStaticCell(CellRef cellRef, Context context, int row, int col) {
        String sheetName = startCellRef.getSheetName();
        int startRow = startCellRef.getRow();
        int startCol = startCellRef.getCol();
        if (!cellRange.isExcluded(row, col)) {
            CellRef relativeCell = cellRange.getCell(row, col);
            CellRef srcCell = new CellRef(sheetName, startRow + row, startCol + col);
            CellRef targetCell = new CellRef(cellRef.getSheetName(), relativeCell.getRow() + cellRef.getRow(), relativeCell.getCol() + cellRef.getCol());
            fireBeforeTransformCell(srcCell, targetCell, context);
            try {
                updateCellDataArea(srcCell, targetCell, context);
                boolean updateRowHeight = parentCommand != null || transformer.isForwardOnly();
                transformer.transform(srcCell, targetCell, context, updateRowHeight);
                cellRange.markAsTransformed(row, col);
            } catch (Exception e) {
                transformer.getLogger().handleTransformException(e, srcCell.toString(), targetCell.toString());
            }
            fireAfterTransformCell(srcCell, targetCell, context);
        }
    }

    private void updateRowHeights(CellRef areaStartCellRef, int relativeStartRow, int relativeEndRow) {
        if (transformer == null) return;
        for (int relativeSrcRow = relativeStartRow; relativeSrcRow <= relativeEndRow; relativeSrcRow++) {
            if (!cellRange.containsCommandsInRow(relativeSrcRow)) {
                int relativeTargetRow = cellRange.findTargetRow(relativeSrcRow);
                int targetRow = areaStartCellRef.getRow() + relativeTargetRow;
                int srcRow = startCellRef.getRow() + relativeSrcRow;
                try {
                    transformer.updateRowHeight(startCellRef.getSheetName(), srcRow, areaStartCellRef.getSheetName(), targetRow);
                } catch (Exception e) {
                    transformer.getLogger().handleUpdateRowHeightsException(e, relativeSrcRow, targetRow);
                }
            }
        }
    }

    /**
     * Within the area, pick one command whise upper-left corner is (one of) the most upper-left.
     * Order of commands is worth.
     * @return a CellRef relative to this area coordinates.
     */
    private CellRef findRelativeTopCommandCellRef() {
        int topCommandRow = startCellRef.getRow() + size.getHeight();
        int topCommandCol = startCellRef.getCol() + size.getWidth();
        for (CommandData data : commandDataList) {
            if (data.getStartCellRef().getRow() <= topCommandRow && data.getStartCellRef().getCol() <= topCommandCol) {
                topCommandRow = data.getStartCellRef().getRow();
                topCommandCol = data.getStartCellRef().getCol();
            }
        }
        return new CellRef(topCommandRow - startCellRef.getRow(), topCommandCol - startCellRef.getCol());
    }

    /**
     * Within the area, pick one command whose lower edge is (one of) the lowest.
     * Order of commands is worth.
     * 
     * FIXME: why not looking at column/width here?
     *
     * @return a CellRef relative to this area coordinates, corresponding to lower-right corner of command
     */
    private CellRef findRelativeBottomCommandCellRef() {
        int bottomCommandRow = startCellRef.getRow();
        int bottomCommandCol = startCellRef.getCol();
        for (CommandData data : commandDataList) {
            if (data.getStartCellRef().getRow() + data.getSize().getHeight() >= bottomCommandRow) {
                bottomCommandRow = data.getStartCellRef().getRow() + data.getSize().getHeight() - 1;
                bottomCommandCol = data.getStartCellRef().getCol() + data.getSize().getWidth() - 1;
            }
        }
        return new CellRef(bottomCommandRow - startCellRef.getRow(), bottomCommandCol - startCellRef.getCol());
    }

    private void fireBeforeApplyEvent(CellRef cellRef, Context context) {
        for (AreaListener areaListener : areaListeners) {
            areaListener.beforeApplyAtCell(cellRef, context);
        }
    }

    private void fireAfterApplyEvent(CellRef cellRef, Context context) {
        for (AreaListener areaListener : areaListeners) {
            areaListener.afterApplyAtCell(cellRef, context);
        }
    }

    @Override
    public void clearCells() {
        if (cellsCleared) return;
        String sheetName = startCellRef.getSheetName();
        int startRow = startCellRef.getRow();
        int startCol = startCellRef.getCol();
        for (int row = 0; row < size.getHeight(); row++) {
            for (int col = 0; col < size.getWidth(); col++) {
                CellRef cellRef = new CellRef(sheetName, startRow + row, startCol + col);
                transformer.clearCell(cellRef);
            }
        }
        transformer.resetArea(getAreaRef());
        cellsCleared = true;
    }

    /**
     * Apply transformer to all cells in range, then mark them as "transformed".
     * Fire before/after tranform events.
     */
    private void transformStaticCells(CellRef cellRef, Context context,
                                      int relativeStartRow, int relativeStartCol,
                                      int relativeEndRow, int relativeEndCol) {
        String sheetName = startCellRef.getSheetName();
        int offsetRow = startCellRef.getRow();
        int startCol = startCellRef.getCol();
        for (int col = 0; col <= relativeEndCol; col++) {
            for (int row = relativeStartRow; row <= relativeEndRow; row++) {
                if (row == relativeStartRow && col < relativeStartCol) continue;
                if (!cellRange.isExcluded(row, col) && !cellRange.isTransformed(row, col)) {
                    CellRef relativeCell = cellRange.getCell(row, col);
                    CellRef srcCell = new CellRef(sheetName, offsetRow + row, startCol + col);
                    CellRef targetCell = new CellRef(cellRef.getSheetName(), relativeCell.getRow() + cellRef.getRow(), relativeCell.getCol() + cellRef.getCol());
                    fireBeforeTransformCell(srcCell, targetCell, context);
                    try {
                        updateCellDataArea(srcCell, targetCell, context);
                        boolean updateRowHeight = parentCommand != null || transformer.isForwardOnly();
                        transformer.transform(srcCell, targetCell, context, updateRowHeight);
                        cellRange.markAsTransformed(row, col);
                    } catch (Exception e) {
                        transformer.getLogger().handleTransformException(e, srcCell.toString(), targetCell.toString());
                    }
                    fireAfterTransformCell(srcCell, targetCell, context);
                }
            }
        }
        if (parentCommand == null) {
            updateRowHeights(cellRef, relativeStartRow, relativeEndRow);
        }
    }

    private void updateCellDataArea(CellRef srcCell, CellRef targetCell, Context context) {
        if (context.isUpdateCellDataArea()) {
            CellData cellData = transformer.getCellData(srcCell);
            if (cellData != null) {
                cellData.setArea(this);
                cellData.addTargetPos(targetCell);
            }
        }
    }

    private void fireBeforeTransformCell(CellRef srcCell, CellRef targetCell, Context context) {
        for (AreaListener areaListener : areaListeners) {
            areaListener.beforeTransformCell(srcCell, targetCell, context);
        }
    }

    private void fireAfterTransformCell(CellRef srcCell, CellRef targetCell, Context context) {
        for (AreaListener areaListener : areaListeners) {
            areaListener.afterTransformCell(srcCell, targetCell, context);
        }
    }

    @Override
    public CellRef getStartCellRef() {
        return startCellRef;
    }

    @Override
    public Size getSize() {
        return size;
    }

    @Override
    public AreaRef getAreaRef() {
        return new AreaRef(startCellRef, size);
    }

    @Override
    public void processFormulas(FormulaProcessor formulaProcessor) {
        formulaProcessor.processAreaFormulas(transformer, this);
    }

    @Override
    public void addAreaListener(AreaListener listener) {
        areaListeners.add(listener);
    }

    @Override
    public List<AreaListener> getAreaListeners() {
        return areaListeners;
    }

    @Override
    public List<Command> findCommandByName(String name) {
        List<Command> commands = new ArrayList<>();
        for (CommandData commandData : commandDataList) {
            if (name != null && name.equals(commandData.getCommand().getName())) {
                commands.add(commandData.getCommand());
            }
        }
        return commands;
    }

    @Override
    public void reset() {
        for (CommandData commandData : commandDataList) {
            commandData.reset();
        }
        transformer.resetTargetCellRefs();
    }
    
    @Override
    public String toString() {
		return startCellRef + " " + size + " " + (parentCommand == null ? "" : parentCommand.getClass().getSimpleName());
    }
}
