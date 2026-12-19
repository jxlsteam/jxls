package org.jxls.transform.poi;

import static org.junit.Assert.assertEquals;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.List;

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

public class StreamingRowHeightTest {
    @Test
    public void preservesStaticRowHeightsAroundEach() throws IOException {
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        try (Workbook template = new XSSFWorkbook()) {
            Sheet source = template.createSheet("Template");
            addRow(source, 0, "Header", 30);
            addRow(source, 1, "${item}", 40);
            addRow(source, 2, "Footer", 50);
            template.createSheet("Result");

            PoiTransformer transformer = new PoiTransformer(template, true, 1, false, false);
            transformer.setLogger(new PoiExceptionThrower());
            try (Workbook workbook = transformer.getWorkbook()) {
                XlsArea area = new XlsArea("Template!A1:A3", transformer);
                area.addCommand("A2:A2", new EachCommand("item", "items", new XlsArea("Template!A2:A2", transformer)));
                ContextImpl context = new ContextImpl();
                context.putVar("items", List.of("one", "two"));
                area.applyAt(new CellRef("Result!A1"), context);
                workbook.write(output);
            }
        }
        try (Workbook workbook = new XSSFWorkbook(new ByteArrayInputStream(output.toByteArray()))) {
            Sheet result = workbook.getSheet("Result");
            assertEquals("Footer", result.getRow(3).getCell(0).getStringCellValue());
            assertEquals(30, result.getRow(0).getHeightInPoints(), 0);
            assertEquals(40, result.getRow(2).getHeightInPoints(), 0);
            assertEquals(50, result.getRow(3).getHeightInPoints(), 0);
        }
    }

    private void addRow(Sheet sheet, int index, String text, int height) {
        Row row = sheet.createRow(index);
        row.setHeightInPoints(height);
        row.createCell(0).setCellValue(text);
    }
}
