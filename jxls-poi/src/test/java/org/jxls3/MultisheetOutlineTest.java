package org.jxls3;

import static org.junit.Assert.assertEquals;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.Test;
import org.jxls.builder.JxlsStreaming;
import org.jxls.entity.Employee;
import org.jxls.transform.poi.JxlsPoiTemplateFillerBuilder;
import org.jxls.transform.poi.PoiSheetCreator;

public class MultisheetOutlineTest {

    @Test
    public void preservesNestedOutlinesWhenCloning() throws Exception {
        verifyOutline(true, JxlsStreaming.STREAMING_OFF, false, 1, 2);
    }

    @Test
    public void preservesNestedOutlinesWithoutCloning() throws Exception {
        verifyOutline(false, JxlsStreaming.STREAMING_OFF, false, 1, 2);
    }

    @Test
    public void preservesNestedOutlinesWhenStreaming() throws Exception {
        verifyOutline(false, JxlsStreaming.STREAMING_ON, false, 1, 2);
    }

    @Test
    public void respectsIgnoreRowPropsWithoutCloning() throws Exception {
        verifyOutline(false, JxlsStreaming.STREAMING_OFF, true, 0, 0);
    }

    private static void verifyOutline(boolean clone, JxlsStreaming streaming, boolean ignoreRowProps,
            int outerLevel, int innerLevel) throws Exception {
        List<Employee> employees = Employee.generateSampleEmployeeData();
        Map<String, Object> data = new HashMap<>();
        data.put("employees", employees);
        List<String> names = employees.stream().map(Employee::getName).toList();
        data.put("sheetNames", names);

        byte[] templateBytes;
        try (InputStream input = MultiSheetTest.class.getResourceAsStream("MultiSheetTest.xlsx");
                XSSFWorkbook template = new XSSFWorkbook(input);
                ByteArrayOutputStream bytes = new ByteArrayOutputStream()) {
            Sheet templateSheet = template.getSheet("template");
            templateSheet.groupRow(2, 3);
            templateSheet.groupRow(3, 3);
            template.write(bytes);
            templateBytes = bytes.toByteArray();
        }

        PoiSheetCreator creator = new PoiSheetCreator();
        creator.setCloneSheet(clone);
        byte[] output = JxlsPoiTemplateFillerBuilder.newInstance()
                .withSheetCreator(creator)
                .withStreaming(streaming)
                .withIgnoreRowProps(ignoreRowProps)
                .withTemplate(new ByteArrayInputStream(templateBytes))
                .buildAndFill(data);
        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(output))) {
            for (String name : names) {
                Sheet sheet = workbook.getSheet(name);
                assertEquals("Outer group on " + name, outerLevel, sheet.getRow(2).getOutlineLevel());
                assertEquals("Nested group on " + name, innerLevel, sheet.getRow(3).getOutlineLevel());
            }
        }
    }
}
