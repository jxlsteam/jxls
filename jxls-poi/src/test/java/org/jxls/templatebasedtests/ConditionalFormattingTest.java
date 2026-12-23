package org.jxls.templatebasedtests;

import static org.junit.Assert.assertEquals;

import java.util.Arrays;
import java.util.List;

import org.junit.Test;
import org.jxls.JxlsTester;
import org.jxls.TestWorkbook;
import org.jxls.common.Context;
import org.jxls.common.ContextImpl;

/**
 * @see IssueB089Test
 * @see IssueB110Test
 */
public class ConditionalFormattingTest {
    private static final double EPSILON = 0.001;

    @Test
    public void shouldCopyConditionalFormatInEachCommandLoop() {
        // Prepare
        Context context = new ContextImpl();
        List<Integer> numbers = Arrays.asList(2, 1, 4, 3, 5);
        context.putVar("numbers", numbers);
        context.putVar("val1", 0);
        context.putVar("val2", 7);
        
        // Test
        JxlsTester tester = JxlsTester.xlsx(getClass());
        tester.processTemplate(context);

        // Verify
        try (TestWorkbook w = tester.getWorkbook()) {
            w.selectSheet(0);
            for (int i = 0; i < numbers.size(); i++) {
                double val = w.getCellValueAsDouble(i + 2, 2);
                assertEquals(numbers.get(i).doubleValue(), val, EPSILON);
            }

            assertEquals(numbers.size() * 2 // for B2 list in template
                    + 2, // for A3:B3 in template (val1, val2)
                    w.getConditionalFormattingSize());

        }
    }

    /**
     * When updateConditionalFormatting is disabled, conditional formatting rules
     * must not be duplicated for each jx:each iteration (performance opt-out, #423).
     */
    @Test
    public void shouldSkipConditionalFormatCopyWhenDisabled() {
        // Prepare
        Context context = new ContextImpl();
        List<Integer> numbers = Arrays.asList(2, 1, 4, 3, 5);
        context.putVar("numbers", numbers);
        context.putVar("val1", 0);
        context.putVar("val2", 7);

        // Test: disable via builder (3.x public API; Context is rebuilt from the data map)
        JxlsTester tester = JxlsTester.xlsx(getClass());
        tester.fill(tester.builder().withUpdateConditionalFormatting(false), context);

        // Verify: cell values still written; CF rules not multiplied per each row
        try (TestWorkbook w = tester.getWorkbook()) {
            w.selectSheet(0);
            for (int i = 0; i < numbers.size(); i++) {
                double val = w.getCellValueAsDouble(i + 2, 2);
                assertEquals(numbers.get(i).doubleValue(), val, EPSILON);
            }

            // Template CF ranges are cleared with the each area; without per-cell
            // updateConditionalFormatting no rules are re-added (was 12 when enabled).
            assertEquals(0, w.getConditionalFormattingSize());
        }
    }
}
