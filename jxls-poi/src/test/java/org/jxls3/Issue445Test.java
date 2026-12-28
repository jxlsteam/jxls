package org.jxls3;

import static org.junit.Assert.assertEquals;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.ClientAnchor;
import org.apache.poi.ss.usermodel.Comment;
import org.apache.poi.ss.usermodel.CreationHelper;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.Test;
import org.jxls.formula.FastFormulaProcessor;
import org.jxls.formula.StandardFormulaProcessor;
import org.jxls.transform.poi.JxlsPoiTemplateFillerBuilder;

/**
 * Joined cell references must work when the sheet name contains a dollar sign.
 *
 * @see <a href="https://github.com/jxlsteam/jxls/issues/445">issue #445</a>
 */
public class Issue445Test {

    private static final List<String> SHEET_NAMES = List.of("Cost$1", "Cost$x", "Cost$");

    @Test
    public void standardFormulaProcessor() throws IOException {
        for (String sheetName : SHEET_NAMES) {
            assertJointedSumFormula(sheetName, JxlsPoiTemplateFillerBuilder.newInstance()
                    .withFormulaProcessor(new StandardFormulaProcessor()));
        }
    }

    @Test
    public void fastFormulaProcessor() throws IOException {
        for (String sheetName : SHEET_NAMES) {
            assertJointedSumFormula(sheetName, JxlsPoiTemplateFillerBuilder.newInstance()
                    .withFormulaProcessor(new FastFormulaProcessor()));
        }
    }

    private void assertJointedSumFormula(String sheetName, JxlsPoiTemplateFillerBuilder builder) throws IOException {
        byte[] template = createTemplate(sheetName);
        Map<String, Object> data = new HashMap<>();
        data.put("items", List.of(1, 2, 3));

        byte[] result = builder.withTemplate(new ByteArrayInputStream(template))
                .withExceptionThrower()
                .buildAndFill(data);

        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(result))) {
            Sheet sheet = workbook.getSheet(sheetName);
            String formula = sheet.getRow(5).getCell(1).getCellFormula();
            assertEquals("Unexpected formula on sheet " + sheetName, "SUM(B2:B5)", formula);
        }
    }

    private static byte[] createTemplate(String sheetName) throws IOException {
        ByteArrayOutputStream template = new ByteArrayOutputStream();
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet(sheetName);
            Cell a1 = sheet.createRow(0).createCell(0);
            a1.setCellValue("Report");
            comment(sheet, a1, "jx:area(lastCell=\"B4\")");
            Row row = sheet.createRow(1);
            Cell a2 = row.createCell(0);
            a2.setCellValue("item");
            comment(sheet, a2, "jx:each(items=\"items\" var=\"e\" lastCell=\"B2\")");
            row.createCell(1).setCellValue("${e}");
            sheet.createRow(2).createCell(1).setCellValue(5);
            sheet.createRow(3).createCell(1).setCellValue("$[SUM(U_(B2,B3))]");
            workbook.write(template);
        }
        return template.toByteArray();
    }

    private static void comment(Sheet sheet, Cell cell, String text) {
        CreationHelper helper = sheet.getWorkbook().getCreationHelper();
        ClientAnchor anchor = helper.createClientAnchor();
        anchor.setCol2(3);
        anchor.setRow1(cell.getRowIndex());
        anchor.setRow2(cell.getRowIndex() + 3);
        Comment comment = sheet.createDrawingPatriarch().createCellComment(anchor);
        comment.setString(helper.createRichTextString(text));
        cell.setCellComment(comment);
    }
}
