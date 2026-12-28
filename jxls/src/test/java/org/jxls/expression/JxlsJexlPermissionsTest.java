package org.jxls.expression;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertFalse;
import static org.junit.Assert.assertNotNull;
import static org.junit.Assert.assertNull;
import static org.junit.Assert.fail;

import java.io.File;
import java.io.IOException;
import java.math.BigDecimal;
import java.nio.file.Files;
import java.sql.Timestamp;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.function.Function;

import org.junit.Before;
import org.junit.Rule;
import org.junit.Test;
import org.junit.rules.TemporaryFolder;

/**
 * Which expressions are possible with the default permissions
 */
public class JxlsJexlPermissionsTest {
    @Rule
    public final TemporaryFolder folder = new TemporaryFolder();
    private final Map<String, Object> data = new HashMap<>();
    private File file;

    @Before
    public void init() throws IOException {
        file = folder.newFile();
        Files.writeString(file.toPath(), "content");
        data.put("e", new Employee());
        data.put("file", file);
        data.put("Math", Math.class);
        data.put("Tools", Employee.class);
        data.put("list", new ArrayList<>(List.of(3, 1, 2)));
        data.put("upper", (Function<String, String>) s -> s.toUpperCase());
        data.put("now", LocalDateTime.of(2026, 12, 27, 18, 0));
        data.put("timestamp", Timestamp.valueOf("2026-12-27 18:00:00"));
    }

    @Test
    public void dataIsAccessible() {
        verify("Elsa", "e.name");
        verify("Elsa", "e.colleagues[0].name");
        verify(1, "e.colleagues.size()");
        verify("b", "e.initials[1]");
        verify(2, "size(e.initials)");
        verify("full time", "e.kind.text");
        verify("FULL", "e.kind.name()");
        verify(1L, "e.attributes.level");
        verify(42, "e.add(41)");
        verify(7, "e.publicField");
        verify("Record", "e.record.title()");
        verify("tool", "Tools.tool()");
    }

    @Test
    public void jdkValueClassesAreAccessible() {
        verify(1984, "e.birthDate.year");
        verify(new BigDecimal("2.5"), "e.payment.setScale(1)");
        verify(2026, "now.year");
        verify(2026, "timestamp.toLocalDateTime().year");
        verify("ELSA", "e.name.toUpperCase()");
        verify("ELSA", "upper.apply(e.name)");
        verify(3L, "list.stream().count()");
        verify(5, "Math.max(1, 5)");
        verify(2, "{'a': 2}.a");
    }

    @Test
    public void restOfTheJvmIsNotAccessible() {
        denied("''.class.forName('java.lang.Runtime')");
        denied("''.class.forName('java.lang.Runtime').getRuntime().availableProcessors()");
        denied("e.getClass().getClassLoader()");
        denied("e.class.classLoader");
        denied("Tools.getClassLoader()");
        denied("e.kind.declaringClass.name");
        denied("new('java.io.FileInputStream', file).read()");
        denied("new('java.lang.ProcessBuilder', ['id'])");
        denied("new('" + Employee.class.getName() + "')");
        denied("#pragma jexl.namespace.tools '" + Employee.class.getName() + "'\ntools:tool()");
        denied("file.delete()");
        assertEquals(true, file.exists());
    }

    @Test
    public void unrestricted() {
        assertNotNull(evaluate("''.class.forName('java.lang.Runtime')", JxlsJexlPermissions.UNRESTRICTED));
        assertEquals(true, evaluate("file.delete()", JxlsJexlPermissions.UNRESTRICTED));
        assertFalse(file.exists());
    }

    private void verify(Object expected, String expression) {
        assertEquals(expression, expected, new JexlExpressionEvaluator(false, true).evaluate(expression, data));
        assertEquals(expression, expected, new JexlExpressionEvaluatorNoThreadLocal(false, true).evaluate(expression, data));
        assertEquals(expression, expected, new ExpressionEvaluatorFactoryJexlImpl(true).createExpressionEvaluator(null).evaluate(expression, data));
        assertEquals(expression, expected, new ExpressionEvaluatorNoThreadLocalFactoryJexlImpl(true).createExpressionEvaluator(null).evaluate(expression, data));
    }

    private void denied(String expression) {
        // JEXL returns null or throws an exception
        Object result = null;
        try {
            result = evaluate(expression, JxlsJexlPermissions.DEFAULT);
        } catch (EvaluationException expected) {
            return;
        }
        if (result != null) {
            fail(expression + " returned " + result);
        }
    }

    private Object evaluate(String expression, JxlsJexlPermissions permissions) {
        return new JexlExpressionEvaluator(false, true, permissions).evaluate(expression, data);
    }

    public static class Employee {
        public final int publicField = 7;

        public String getName() {
            return "Elsa";
        }

        public LocalDate getBirthDate() {
            return LocalDate.of(1984, 3, 1);
        }

        public BigDecimal getPayment() {
            return new BigDecimal("2.50");
        }

        public List<Employee> getColleagues() {
            return List.of(new Employee());
        }

        public String[] getInitials() {
            return new String[] { "a", "b" };
        }

        public Map<String, Object> getAttributes() {
            return Map.of("level", 1L);
        }

        public Kind getKind() {
            return Kind.FULL;
        }

        public Rec getRecord() {
            return new Rec("Record");
        }

        public int add(int number) {
            return number + 1;
        }

        public static String tool() {
            return "tool";
        }
    }

    public enum Kind {
        FULL;

        public String getText() {
            return "full time";
        }
    }

    public record Rec(String title) {
    }
}
