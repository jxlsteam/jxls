package org.jxls.transform.poi;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertFalse;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.List;

import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jxls.area.XlsArea;
import org.jxls.command.AutoRowHeightCommand;
import org.jxls.command.EachCommand;
import org.jxls.common.CellRef;
import org.jxls.common.ContextImpl;
import org.jxls.common.PoiExceptionThrower;
import org.junit.Test;

public class StreamingAutoHeightTest {
    @Test
    public void resetsHeightOfExistingAndAppendedRows() throws IOException {
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        List<String> items = List.of("first", "second");
        try (Workbook input = new XSSFWorkbook()) {
            var row = input.createSheet("Data").createRow(0);
            row.setHeightInPoints(45);
            row.createCell(0).setCellValue("${item}");

            var transformer = new SelectSheetsForStreamingPoiTransformer(input, true, 1, false, false);
            transformer.setLogger(new PoiExceptionThrower());
            try (Workbook workbook = transformer.getWorkbook()) {
                var area = new XlsArea("Data!A1:A1", transformer);
                var autoHeight = new AutoRowHeightCommand();
                autoHeight.addArea(new XlsArea("Data!A1:A1", transformer));
                area.addCommand("A1:A1", autoHeight);
                var context = new ContextImpl();
                context.putVar("items", items);
                new EachCommand("item", "items", area).applyAt(new CellRef("Data!A1"), context);
                workbook.write(output);
            }
        }

        try (var workbook = new XSSFWorkbook(new ByteArrayInputStream(output.toByteArray()))) {
            for (int i = 0; i < items.size(); i++) {
                var row = workbook.getSheet("Data").getRow(i);
                assertEquals(items.get(i), row.getCell(0).getStringCellValue());
                assertFalse(row.getCTRow().isSetHt());
            }
        }
    }
}
