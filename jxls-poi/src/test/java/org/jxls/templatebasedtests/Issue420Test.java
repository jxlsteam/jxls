package org.jxls.templatebasedtests;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertNotNull;
import static org.junit.Assert.assertTrue;

import java.util.HashMap;
import java.util.List;
import java.util.Map;

import org.apache.poi.ss.util.PaneInformation;
import org.junit.Test;
import org.jxls.Jxls3Tester;
import org.jxls.TestWorkbook;
import org.jxls.entity.Employee;
import org.jxls.transform.poi.JxlsPoiTemplateFillerBuilder;

/**
 * Issue 420: JXLS rendering does not preserve worksheet freeze pane state
 * on sheets using jx:each row expansion.
 *
 * @see <a href="https://github.com/jxlsteam/jxls/issues/420">issue 420</a>
 */
public class Issue420Test {

    @Test
    public void freezePaneOnEachSheet() {
        // Prepare
        Map<String, Object> data = new HashMap<>();
        data.put("employees", Employee.generateSampleEmployeeData());

        // Test: jx:each row expansion on the sheet itself
        Jxls3Tester tester = Jxls3Tester.xlsx(getClass());
        tester.test(data, JxlsPoiTemplateFillerBuilder.newInstance());

        // Verify
        try (TestWorkbook w = tester.getWorkbook()) {
            w.selectSheet("Sheet1");
            assertEquals("Elsa", w.getCellValueAsString(2, 1)); // A2: expansion has happened
            assertEquals("Name", w.getCellValueAsString(1, 1)); // A1: static header kept
            assertFrozenTopRow(w);
        }
    }

    @Test
    public void freezePaneOnMultisheet() {
        // Prepare
        Map<String, Object> data = new HashMap<>();
        List<Employee> employees = Employee.generateSampleEmployeeData();
        data.put("employees", employees);
        data.put("sheetNames", employees.stream().map(Employee::getName).toList());

        // Test: jx:each with multisheet attribute creates a sheet per employee
        Jxls3Tester tester = Jxls3Tester.xlsx(getClass(), "multisheet");
        tester.test(data, JxlsPoiTemplateFillerBuilder.newInstance());

        // Verify
        try (TestWorkbook w = tester.getWorkbook()) {
            for (Employee employee : employees) {
                w.selectSheet(employee.getName());
                assertEquals(employee.getName(), w.getCellValueAsString(2, 1)); // A2
                assertFrozenTopRow(w);
            }
        }
    }

    @Test
    public void freezePaneOnMultisheetXls() {
        // Prepare
        Map<String, Object> data = new HashMap<>();
        List<Employee> employees = Employee.generateSampleEmployeeData();
        data.put("employees", employees);
        data.put("sheetNames", employees.stream().map(Employee::getName).toList());

        // Test: .xls workbooks cannot use cloneSheet(), so PoiSheetCreator
        // creates the target sheets with createSheet() + copySheetSetup()
        Jxls3Tester tester = new Jxls3Tester(getClass(), "Issue420Test_multisheet.xls");
        tester.test(data, JxlsPoiTemplateFillerBuilder.newInstance());

        // Verify
        try (TestWorkbook w = tester.getWorkbook()) {
            for (Employee employee : employees) {
                w.selectSheet(employee.getName());
                assertEquals(employee.getName(), w.getCellValueAsString(2, 1)); // A2
                assertFrozenTopRow(w);
            }
        }
    }

    private void assertFrozenTopRow(TestWorkbook w) {
        PaneInformation pane = w.getPaneInformation();
        assertNotNull("Freeze pane was lost!", pane);
        assertTrue("Pane is not a freeze pane!", pane.isFreezePane());
        assertEquals(1, pane.getHorizontalSplitTopRow());
    }
}
