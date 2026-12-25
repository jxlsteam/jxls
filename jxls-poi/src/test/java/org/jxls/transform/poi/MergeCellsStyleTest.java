package org.jxls.transform.poi;

import static org.junit.Assert.assertEquals;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.List;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jxls.area.XlsArea;
import org.jxls.command.EachCommand;
import org.jxls.command.MergeCellsCommand;
import org.jxls.common.CellRef;
import org.jxls.common.ContextImpl;
import org.jxls.common.PoiExceptionThrower;
import org.junit.Test;

public class MergeCellsStyleTest {
    @Test
    public void keepsTemplateBordersAfterSingleRowGroups() throws IOException {
        var output = new ByteArrayOutputStream();
        try (var workbook = new XSSFWorkbook()) {
            var row = workbook.createSheet("Data").createRow(0);
            var cell = row.createCell(0);
            cell.setCellValue("${count}");
            var style = workbook.createCellStyle();
            style.setBorderBottom(BorderStyle.THICK);
            cell.setCellStyle(style);
            row.createCell(1).setCellValue("plain");

            var transformer = new PoiTransformer(workbook, false);
            transformer.setLogger(new PoiExceptionThrower());
            var area = new XlsArea("Data!A1:B1", transformer);
            var merge = new MergeCellsCommand();
            merge.setRows("count");
            merge.addArea(new XlsArea("Data!A1:A1", transformer));
            area.addCommand("A1:A1", merge);
            var context = new ContextImpl();
            context.putVar("counts", List.of(1, 1, 4, 2));
            new EachCommand("count", "counts", area).applyAt(new CellRef("Data!A1"), context);
            workbook.write(output);
        }

        try (var workbook = new XSSFWorkbook(new ByteArrayInputStream(output.toByteArray()))) {
            var sheet = workbook.getSheet("Data");
            assertEquals("A3:A6", sheet.getMergedRegion(0).formatAsString());
            assertEquals("A7:A8", sheet.getMergedRegion(1).formatAsString());
            assertEquals(BorderStyle.THICK, sheet.getRow(5).getCell(0).getCellStyle().getBorderBottom());
            assertEquals(BorderStyle.THICK, sheet.getRow(7).getCell(0).getCellStyle().getBorderBottom());
            assertEquals(HorizontalAlignment.GENERAL, sheet.getRow(0).getCell(1).getCellStyle().getAlignment());
        }
    }
}
