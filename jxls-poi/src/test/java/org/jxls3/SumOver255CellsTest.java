package org.jxls3;

import static org.junit.Assert.assertEquals;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.stream.IntStream;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.Test;
import org.jxls.area.XlsArea;
import org.jxls.command.EachCommand;
import org.jxls.common.CellRef;
import org.jxls.common.ContextImpl;
import org.jxls.common.PoiExceptionThrower;
import org.jxls.formula.StandardFormulaProcessor;
import org.jxls.transform.poi.PoiTransformer;

/**
 * Each item takes two rows, so that the cells of the sum are not a single range.
 */
public class SumOver255CellsTest {

    @Test
    public void sum() throws IOException {
        assertEquals(sumOf(300), evaluate("SUM(A1)", 300), 0.001);
    }

    @Test
    public void sumWithFactor() throws IOException {
        assertEquals(sumOf(255) * 2, evaluate("SUM(A1)*2", 255), 0.001);
        assertEquals(sumOf(256) * 2, evaluate("SUM(A1)*2", 256), 0.001);
    }

    @Test
    public void twoSums() throws IOException {
        // column B has the tenfold value
        assertEquals(sumOf(300) * -9, evaluate("SUM(A1)-SUM(B1)", 300), 0.001);
    }

    @Test
    public void sumWithSecondArgument() throws IOException {
        assertEquals(sumOf(300) + 5, evaluate("SUM(A1,5)", 300), 0.001);
    }

    @Test
    public void sumWithSecondArgumentAtLimit() throws IOException {
        assertEquals(sumOf(255) + 5, evaluate("SUM(A1,5)", 255), 0.001);
    }

    @Test
    public void twoCellsInOneSum() throws IOException {
        assertEquals(sumOf(200) * 11, evaluate("SUM(A1,B1)", 200), 0.001);
        assertEquals(sumOf(200) * 2, evaluate("SUM(A1,A1)", 200), 0.001);
    }

    @Test
    public void sumIgnoresText() throws IOException {
        // column C has text for every second item
        assertEquals(sumOf(300) - 150 * 150, evaluate("SUM(C1)", 300), 0.001);
    }

    @Test
    public void sumWithParentheses() throws IOException {
        assertEquals(sumOf(300) * 2, evaluate("SUM((A1)*2)", 300), 0.001);
    }

    @Test
    public void sumOverManyCells() throws IOException {
        assertEquals(sumOf(1000), evaluate("SUM(A1)", 1000), 0.001);
    }

    @Test
    public void sumInsideOtherFunction() throws IOException {
        assertEquals(sumOf(300), evaluate("ROUND(SUM(A1),2)", 300), 0.001);
    }

    @Test
    public void otherFunctionKeepsItsCells() throws IOException {
        // the maximum of column B is 2000
        assertEquals(sumOf(200) / 2000, evaluate("SUM(A1)/MAX(B1)", 200), 0.001);
    }

    private double sumOf(int n) {
        return n * (n + 1) / 2d;
    }

    private double evaluate(String formula, int numberOfItems) throws IOException {
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        try (Workbook template = new XSSFWorkbook()) {
            Sheet source = template.createSheet("Template");
            Row row = source.createRow(0);
            row.createCell(0).setCellValue("${item}");
            row.createCell(1).setCellValue("${item * 10}");
            row.createCell(2).setCellValue("${item % 2 == 0 ? item : 'n/a'}");
            source.createRow(1).createCell(0).setCellValue("text");
            source.createRow(2).createCell(0).setCellFormula(formula);
            template.createSheet("Result");

            PoiTransformer transformer = new PoiTransformer(template, false);
            transformer.setLogger(new PoiExceptionThrower());
            XlsArea area = new XlsArea("Template!A1:C3", transformer);
            area.addCommand("A1:C2", new EachCommand("item", "items", new XlsArea("Template!A1:C2", transformer)));
            ContextImpl context = new ContextImpl();
            context.putVar("items", IntStream.rangeClosed(1, numberOfItems).boxed().toList());
            area.applyAt(new CellRef("Result!A1"), context);
            area.processFormulas(new StandardFormulaProcessor());
            template.write(output);
        }
        try (Workbook workbook = new XSSFWorkbook(new ByteArrayInputStream(output.toByteArray()))) {
            Cell cell = workbook.getSheet("Result").getRow(numberOfItems * 2).getCell(0);
            return workbook.getCreationHelper().createFormulaEvaluator().evaluate(cell).getNumberValue();
        }
    }
}
