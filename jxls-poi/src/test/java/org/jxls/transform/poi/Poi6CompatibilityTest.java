package org.jxls.transform.poi;

import static org.junit.Assert.assertEquals;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.FormulaError;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jxls.area.XlsArea;
import org.jxls.common.CellRef;
import org.jxls.common.ContextImpl;
import org.jxls.common.PoiExceptionThrower;
import org.junit.Test;

/**
 * Regression tests for Apache POI 6 formula evaluation behavior observed through Jxls.
 */
public class Poi6CompatibilityTest {

    @Test
    public void writesFormulaErrorsAsValues() throws IOException {
        try (XSSFWorkbook template = new XSSFWorkbook()) {
            byte[] result = prepare(template, "REPT(\"x\",-1)");
            try (XSSFWorkbook output = new XSSFWorkbook(new ByteArrayInputStream(result))) {
                XSSFCell cell = (XSSFCell) output.getSheet("Data").getRow(0).getCell(1);
                assertEquals(CellType.FORMULA, cell.getCellType());
                assertEquals(CellType.ERROR, cell.getCachedFormulaResultType());
                assertEquals(FormulaError.VALUE.getCode(), cell.getErrorCellValue());
                assertEquals("transformed", output.getSheet("Data").getRow(0).getCell(0).getStringCellValue());
            }
        }
    }

    @Test
    public void evaluatesPowerPrecedenceLikeExcel() throws IOException {
        try (XSSFWorkbook template = new XSSFWorkbook()) {
            byte[] result = prepare(template, "-2^2");
            try (XSSFWorkbook output = new XSSFWorkbook(new ByteArrayInputStream(result))) {
                XSSFCell cell = (XSSFCell) output.getSheet("Data").getRow(0).getCell(1);
                assertEquals(CellType.NUMERIC, cell.getCachedFormulaResultType());
                assertEquals(4d, cell.getNumericCellValue(), 0d);
            }
        }
    }

    private byte[] prepare(XSSFWorkbook template, String formula) throws IOException {
        Sheet sheet = template.createSheet("Data");
        Row row = sheet.createRow(0);
        row.createCell(0).setCellValue("${value}");
        row.createCell(1).setCellFormula(formula);

        ContextImpl context = new ContextImpl();
        context.putVar("value", "transformed");

        ByteArrayOutputStream output = new ByteArrayOutputStream();
        PoiTransformer transformer = new PoiTransformer(template, false);
        transformer.setOutputStream(output);
        transformer.setEvaluateFormulas(true);
        transformer.setLogger(new PoiExceptionThrower());
        new XlsArea("Data!A1", transformer).applyAt(new CellRef("Data!A1"), context);
        transformer.write();
        return output.toByteArray();
    }
}
