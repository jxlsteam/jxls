package org.jxls3;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertFalse;
import static org.junit.Assert.assertNotNull;
import static org.junit.Assert.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.function.Consumer;
import java.util.stream.IntStream;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Comment;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFClientAnchor;
import org.apache.poi.xssf.usermodel.XSSFRichTextString;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.Test;
import org.jxls.builder.JxlsStreaming;
import org.jxls.entity.Employee;
import org.jxls.transform.poi.JxlsPoiTemplateFillerBuilder;
import org.jxls.transform.poi.PoiSheetCreator;

public class MultisheetOutlineTest {

    private enum Mode {
        CLONE, NEW_SHEET, STREAM, SMALL_WINDOW, IGNORE_ROW_PROPS, RETAIN_CELLS
    }

    @Test
    public void preservesNestedOutlinesWhenCloning() throws Exception {
        verify(Mode.CLONE, List.of(), sheet -> {}, sheet -> assertLevels(sheet, 0, 1, 2));
    }

    @Test
    public void preservesNestedOutlinesWithoutCloning() throws Exception {
        verify(Mode.NEW_SHEET, List.of(), sheet -> {}, sheet -> assertLevels(sheet, 0, 1, 2));
    }

    @Test
    public void preservesNestedOutlinesWhenStreaming() throws Exception {
        verify(Mode.STREAM, List.of(), sheet -> {}, sheet -> assertLevels(sheet, 0, 1, 2));
    }

    @Test
    public void respectsIgnoreRowPropsWithoutCloning() throws Exception {
        verify(Mode.IGNORE_ROW_PROPS, List.of(), sheet -> {}, sheet -> assertLevels(sheet, 0, 0, 0));
    }

    @Test
    public void expandedRowsDoNotInheritClonedOutlines() throws Exception {
        verify(Mode.CLONE, List.of("first", "second"), sheet -> repeat(sheet, 0, "B2"),
                sheet -> assertLevels(sheet, 0, 0, 1, 2));
        verify(Mode.CLONE, List.of("first", "second", "third"), sheet -> repeat(sheet, 0, "B2"),
                sheet -> assertLevels(sheet, 0, 0, 0, 1, 2));
    }

    @Test
    public void expansionDoesNotDependOnClearingTemplateCells() throws Exception {
        verify(Mode.RETAIN_CELLS, List.of("first", "second"), sheet -> repeat(sheet, 0, "B2"),
                sheet -> assertLevels(sheet, 0, 0, 1, 2));
    }

    @Test
    public void partialWidthLoopKeepsTheDeeperOutlineFromAnotherColumn() throws Exception {
        verifyAllModes(List.of("first", "second"), sheet -> repeat(sheet, 1, "B2"), sheet -> {
            assertEquals("Payment:", sheet.getRow(3).getCell(0).getStringCellValue());
            assertLevels(sheet, 0, 1, 2, 2);
        });
    }

    @Test
    public void emptyLoopRemovesOnlyObsoleteTemplateOutlines() throws Exception {
        verify(Mode.CLONE, List.of(), sheet -> {
            repeat(sheet, 0, "B2");
            sheet.createRow(6).createCell(0).setCellValue("Footer");
            sheet.groupRow(6, 6);
        }, sheet -> {
            assertLevels(sheet, 1, 2);
            Row trailing = sheet.getRow(3);
            assertTrue(trailing == null || trailing.getOutlineLevel() == 0);
            assertEquals(1, sheet.getRow(6).getOutlineLevel());
        });
    }

    @Test
    public void preservesGroupedRowsWithoutCellsAfterExpansion() throws Exception {
        verifyAllModes(List.of("first", "second", "third"), sheet -> {
            repeat(sheet, 0, "B2");
            Row row = sheet.getRow(2);
            row.removeCell(row.getCell(0));
            row.removeCell(row.getCell(1));
        }, sheet -> {
            assertEquals("second", sheet.getRow(2).getCell(0).getStringCellValue());
            assertLevels(sheet, 0, 0, 0, 1, 2);
        });
    }

    @Test
    public void collapsedGroupMovesWithItsRows() throws Exception {
        verifyAllModes(List.of("first", "second", "third"), sheet -> {
            repeat(sheet, 0, "B2");
            sheet.setRowGroupCollapsed(2, true);
        }, sheet -> {
            assertLevels(sheet, 0, 0, 0, 1, 2);
            assertFalse(sheet.getRow(2).getZeroHeight());
            assertFalse(sheet.getRow(3).getZeroHeight());
            assertTrue(sheet.getRow(4).getZeroHeight());
            assertTrue(sheet.getRow(5).getZeroHeight());
            assertFalse(sheet.getRow(4).getCTRow().getCollapsed());
            assertTrue(sheet.getRow(6).getCTRow().getCollapsed());
        });
    }

    @Test
    public void repeatsGroupedBlocksAndPreservesDeepOutlines() throws Exception {
        verifyAllModes(List.of("first", "second", "third"), sheet -> {
            repeat(sheet, 0, "B3");
            for (int i = 0; i < 5; i++) {
                sheet.groupRow(3, 3);
            }
        }, sheet -> assertLevels(sheet, 0, 1, 0, 1, 0, 1, 7));
    }

    @Test
    public void streamingKeepsDetailCellsWhenTheCollapsedSummaryExceedsTheWindow() throws Exception {
        List<String> items = IntStream.range(0, 150).mapToObj(i -> "item" + i).toList();
        verify(Mode.SMALL_WINDOW, items, sheet -> {
            repeat(sheet, 0, "B2");
            sheet.setRowGroupCollapsed(2, true);
        }, sheet -> {
            for (int i = 0; i < items.size(); i++) {
                Row row = sheet.getRow(i + 1);
                assertEquals(items.get(i), row.getCell(0).getStringCellValue());
                assertEquals(0, row.getOutlineLevel());
                assertFalse(row.getZeroHeight());
            }
            assertNotNull(sheet.getRow(151).getCell(1));
            assertEquals(1, sheet.getRow(151).getOutlineLevel());
            assertEquals(2, sheet.getRow(152).getOutlineLevel());
            assertTrue(sheet.getRow(153).getCTRow().getCollapsed());
        });
    }

    private static void repeat(XSSFSheet sheet, int column, String lastCell) {
        Cell cell = sheet.getRow(1).getCell(column);
        Comment comment = sheet.createDrawingPatriarch().createCellComment(
                new XSSFClientAnchor(0, 0, 0, 0, column, 1, 3, 4));
        comment.setString(new XSSFRichTextString("jx:each(items=\"items\" var=\"item\" lastCell=\"" + lastCell + "\")"));
        cell.setCellComment(comment);
        cell.setCellValue("${item}");
    }

    private static void assertLevels(Sheet sheet, int... levels) {
        for (int i = 0; i < levels.length; i++) {
            String message = sheet.getSheetName() + " row " + (i + 2);
            Row row = sheet.getRow(i + 1);
            assertNotNull(message, row);
            assertEquals(message, levels[i], row.getOutlineLevel());
        }
    }

    private static void verifyAllModes(List<String> items, Consumer<XSSFSheet> setup,
            Consumer<XSSFSheet> check) throws Exception {
        verify(Mode.CLONE, items, setup, check);
        verify(Mode.NEW_SHEET, items, setup, check);
        verify(Mode.STREAM, items, setup, check);
    }

    private static void verify(Mode mode, List<String> items, Consumer<XSSFSheet> setup,
            Consumer<XSSFSheet> check) throws Exception {
        List<Employee> employees = Employee.generateSampleEmployeeData().subList(0, 2);
        Map<String, Object> data = new HashMap<>();
        data.put("employees", employees);
        data.put("items", items);
        List<String> names = employees.stream().map(Employee::getName).toList();
        data.put("sheetNames", names);

        byte[] templateBytes;
        try (InputStream input = MultiSheetTest.class.getResourceAsStream("MultiSheetTest.xlsx");
                XSSFWorkbook template = new XSSFWorkbook(input);
                ByteArrayOutputStream bytes = new ByteArrayOutputStream()) {
            XSSFSheet templateSheet = template.getSheet("template");
            templateSheet.groupRow(2, 3);
            templateSheet.groupRow(3, 3);
            setup.accept(templateSheet);
            template.write(bytes);
            templateBytes = bytes.toByteArray();
        }

        PoiSheetCreator creator = new PoiSheetCreator();
        creator.setCloneSheet(mode == Mode.CLONE || mode == Mode.RETAIN_CELLS);
        JxlsStreaming streaming = switch (mode) {
            case STREAM -> JxlsStreaming.STREAMING_ON;
            case SMALL_WINDOW -> JxlsStreaming.STREAMING_ON.withOptions(2, false, false);
            default -> JxlsStreaming.STREAMING_OFF;
        };
        byte[] output = JxlsPoiTemplateFillerBuilder.newInstance()
                .withExceptionThrower()
                .withSheetCreator(creator)
                .withClearTemplateCells(mode != Mode.RETAIN_CELLS)
                .withStreaming(streaming)
                .withIgnoreRowProps(mode == Mode.IGNORE_ROW_PROPS)
                .withTemplate(new ByteArrayInputStream(templateBytes))
                .buildAndFill(data);
        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(output))) {
            for (String name : names) {
                check.accept(workbook.getSheet(name));
            }
        }
    }
}
