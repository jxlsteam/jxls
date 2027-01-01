package org.jxls.transform.poi;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.jxls.common.CellData;
import org.jxls.common.CellRef;
import org.jxls.common.RowData;

/**
 * Row data wrapper for POI row
 * 
 * @author Leonid Vysochyn
 */
public class PoiRowData extends RowData {
    private Row row;
    private int outlineLevel;
    private boolean hidden;
    private boolean endsCollapsedGroup;
    private PoiSheetData poiSheetData;

    public static RowData createRowData(PoiSheetData poiSheetData, Row row, PoiTransformer transformer) {
        if (row == null) {
            return null;
        }
        PoiRowData rowData = new PoiRowData();
        rowData.poiSheetData = poiSheetData;
        rowData.setTransformer(transformer);
        rowData.row = row;
        rowData.height = row.getHeight();
        rowData.outlineLevel = row.getOutlineLevel();
        if (rowData.outlineLevel > 0) {
            rowData.hidden = row.getZeroHeight();
            Row next = row.getSheet().getRow(row.getRowNum() + 1);
            rowData.endsCollapsedGroup = next instanceof XSSFRow summary && summary.getCTRow().getCollapsed();
        }
        int numberOfCells = row.getLastCellNum();
        for (int cellIndex = 0; cellIndex < numberOfCells; cellIndex++) {
            org.apache.poi.ss.usermodel.Cell cell = row.getCell(cellIndex);
            if (cell != null) {
                CellData cellData = PoiCellData.createCellData(rowData, new CellRef(row.getSheet().getSheetName(), row.getRowNum(), cellIndex), cell);
                cellData.setTransformer(transformer);
                rowData.addCellData(cellData);
            } else {
                rowData.addCellData(null);
            }
        }
        return rowData;
    }

    int getOutlineLevel() {
        return outlineLevel;
    }

    boolean isHidden() {
        return hidden;
    }

    boolean endsCollapsedGroup() {
        return endsCollapsedGroup;
    }

    public Row getRow() {
        return row;
    }

    public PoiSheetData getPoiSheetData() {
        return poiSheetData;
    }
}
