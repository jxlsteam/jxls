package org.jxls.command;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertNull;
import static org.junit.Assert.assertThrows;
import static org.junit.Assert.assertTrue;

import java.lang.reflect.Proxy;
import java.util.ArrayList;
import java.util.Collection;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import org.apache.commons.beanutils2.BasicDynaClass;
import org.apache.commons.beanutils2.DynaBean;
import org.apache.commons.beanutils2.DynaProperty;
import org.jxls.area.Area;
import org.jxls.common.CellRef;
import org.jxls.common.Context;
import org.jxls.common.ContextImpl;
import org.jxls.common.GroupData;
import org.jxls.common.JxlsException;
import org.jxls.common.ObjectPropertyAccess;
import org.jxls.common.Size;
import org.jxls.expression.ExpressionEvaluatorFactoryJexlImpl;
import org.jxls.expression.JxlsJexlPermissions;
import org.jxls.functions.DoubleSummarizerBuilder;
import org.jxls.functions.GroupSum;
import org.jxls.logging.JxlsLogger;
import org.jxls.transform.ExpressionEvaluatorContext;
import org.jxls.util.OrderByComparator;
import org.junit.Test;

public class RestrictedTemplatePropertiesTest {

    @Test
    public void restrictedBeanPropertyIsDenied() {
        Employee employee = new Employee("A", 100.0, new Manager("secret"));
        Context context = context(JxlsJexlPermissions.RESTRICTED);
        assertThrows(Exception.class, () -> ObjectPropertyAccess.getObjectProperty(context, employee, "manager.apiKey"));
        assertThrows(Exception.class, () -> ObjectPropertyAccess.getObjectProperty(context, employee, "class.name"));
        assertThrows(Exception.class, () -> ObjectPropertyAccess.getObjectProperty(context, employee, "name"));
    }

    @Test
    public void mapEntriesStayDirectlyReadable() throws Exception {
        Context context = context(JxlsJexlPermissions.RESTRICTED);
        Map<String, Object> row = new HashMap<>();
        row.put("name", "A");
        row.put("manager", Map.of("apiKey", "from-map"));
        row.put("manager.apiKey", "exact-key");
        assertEquals("A", ObjectPropertyAccess.getObjectProperty(context, row, "name"));
        assertEquals("exact-key", ObjectPropertyAccess.getObjectProperty(context, row, "manager.apiKey"));
        row.remove("manager.apiKey");
        assertEquals("from-map", ObjectPropertyAccess.getObjectProperty(context, row, "manager.apiKey"));
        row.put("manager", new Manager("secret"));
        assertThrows(Exception.class, () -> ObjectPropertyAccess.getObjectProperty(context, row, "manager.apiKey"));
    }

    @Test
    public void missingMapKeyThatIsNotAnIdentifierReturnsNull() throws Exception {
        // A key such as "order-no" works on master for rows which have it, and a row
        // without it must give null instead of failing the whole report.
        Context context = context(JxlsJexlPermissions.UNRESTRICTED);
        assertNull(ObjectPropertyAccess.getObjectProperty(context, new HashMap<>(), "order-no"));
        assertEquals("A", ObjectPropertyAccess.getObjectProperty(context, Map.of("order-no", "A"), "order-no"));
        OrderByComparator<Object> comparator = new OrderByComparator<>(List.of("order-no"), context);
        comparator.compare(Map.of("order-no", "A"), new HashMap<>()); // must not throw
        Collection<GroupData> groups = EachCommand.groupIterable(
                List.of(Map.of("order-no", "A"), new HashMap<>()), "e.order-no", null, "e", context, null);
        assertEquals(2, groups.size());
    }

    @Test
    public void nonAsciiBeanPropertyStillWorksAndStaysRestricted() throws Exception {
        GermanEmployee employee = new GermanEmployee();
        Context unrestricted = context(JxlsJexlPermissions.UNRESTRICTED);
        assertEquals("Hauptstraße", ObjectPropertyAccess.getObjectProperty(unrestricted, employee, "straße"));
        Context restricted = context(JxlsJexlPermissions.RESTRICTED);
        assertThrows(Exception.class, () -> ObjectPropertyAccess.getObjectProperty(restricted, employee, "straße"));
    }

    @Test
    public void dynaBeanEntriesStayDirectlyReadable() throws Exception {
        Context context = context(JxlsJexlPermissions.RESTRICTED);
        BasicDynaClass dynaClass = new BasicDynaClass("employee", null, new DynaProperty[] {
                new DynaProperty("name", String.class), new DynaProperty("manager", Object.class) });
        DynaBean bean = dynaClass.newInstance();
        bean.set("name", "A");
        bean.set("manager", new Manager("secret"));
        assertEquals("A", ObjectPropertyAccess.getObjectProperty(context, bean, "name"));
        assertThrows(Exception.class, () -> ObjectPropertyAccess.getObjectProperty(context, bean, "manager.apiKey"));
    }

    @Test
    public void unrestrictedMappedAndNestedPropertiesStillWork() throws Exception {
        Context context = context(JxlsJexlPermissions.UNRESTRICTED);
        Employee employee = new Employee("A", 100.0, new Manager("secret"));
        employee.setAttributes(Map.of("city", "Paris"));
        assertEquals("secret", ObjectPropertyAccess.getObjectProperty(context, employee, "manager.apiKey"));
        assertEquals("Paris", ObjectPropertyAccess.getObjectProperty(context, employee, "attributes(city)"));
    }

    @Test
    public void gridPropsUseExpressionPermissions() {
        Context context = context(JxlsJexlPermissions.RESTRICTED);
        context.putVar("rows", List.of(new Employee("A", 100.0, new Manager("secret"))));
        List<Object> cells = new ArrayList<>();
        GridCommand grid = new GridCommand(null, "rows", "manager.apiKey", capturingArea(new ArrayList<>()), capturingArea(cells));
        assertThrows(JxlsException.class, () -> grid.applyAt(new CellRef("Sheet", 0, 0), context));
        assertTrue(cells.isEmpty());
    }

    @Test
    public void gridPropsReadMapRows() {
        Context context = context(JxlsJexlPermissions.RESTRICTED);
        context.putVar("rows", List.of(Map.of("name", "A", "salary", 100.0)));
        List<Object> cells = new ArrayList<>();
        GridCommand grid = new GridCommand(null, "rows", "name,salary", capturingArea(new ArrayList<>()), capturingArea(cells));
        grid.applyAt(new CellRef("Sheet", 0, 0), context);
        assertEquals(List.of("A", 100.0), cells);
    }

    @Test
    public void groupByUsesExpressionPermissions() {
        Context context = context(JxlsJexlPermissions.RESTRICTED);
        List<Employee> employees = List.of(new Employee("A", 100.0, new Manager("secret")));
        assertThrows(JxlsException.class,
                () -> EachCommand.groupIterable(employees, "e.manager.apiKey", null, "e", context, null));
        Collection<GroupData> groups = EachCommand.groupIterable(List.of(Map.of("name", "A")), "e.name", null, "e", context, null);
        assertEquals(Map.of("name", "A"), groups.iterator().next().getItem());
    }

    @Test
    public void groupByFailureFollowsLoggerPolicy() {
        Context context = context(JxlsJexlPermissions.RESTRICTED);
        List<Employee> employees = List.of(new Employee("A", 100.0, new Manager("secret")));
        // Logging configuration: the failure is handed to the logger and grouping
        // continues with the "null" group, as it did before this change. The
        // denied value itself is never used as a group key.
        List<String> handled = new ArrayList<>();
        Collection<GroupData> groups = EachCommand.groupIterable(
                employees, "e.manager.apiKey", null, "e", context, logger(handled, false));
        assertEquals(1, groups.size());
        assertEquals(employees.get(0), groups.iterator().next().getItem());
        assertTrue(!handled.isEmpty());
        assertTrue(handled.stream().allMatch("manager.apiKey"::equals));
        // Throwing configuration: the logger exception propagates.
        assertThrows(JxlsException.class, () -> EachCommand.groupIterable(
                employees, "e.manager.apiKey", null, "e", context, logger(new ArrayList<>(), true)));
    }

    private JxlsLogger logger(List<String> handled, boolean throwing) {
        return (JxlsLogger) Proxy.newProxyInstance(getClass().getClassLoader(), new Class<?>[] { JxlsLogger.class },
                (proxy, method, args) -> {
                    if ("handleGetObjectPropertyException".equals(method.getName())) {
                        handled.add((String) args[2]);
                        if (throwing) {
                            throw new JxlsException("Failed to get property", (Exception) args[0]);
                        }
                    }
                    return null;
                });
    }

    @Test
    public void orderByUsesExpressionPermissions() {
        Context context = context(JxlsJexlPermissions.RESTRICTED);
        OrderByComparator<Object> comparator = new OrderByComparator<>(List.of("manager.apiKey"), context);
        Employee a = new Employee("A", 100.0, new Manager("a"));
        Employee b = new Employee("B", 200.0, new Manager("b"));
        assertThrows(JxlsException.class, () -> comparator.compare(a, b));
        OrderByComparator<Object> mapComparator = new OrderByComparator<>(List.of("name"), context);
        assertTrue(mapComparator.compare(Map.of("name", "A"), Map.of("name", "B")) < 0);
    }

    @Test
    public void groupSumUsesExpressionPermissions() {
        Context context = context(JxlsJexlPermissions.RESTRICTED);
        GroupSum<Double> groupSum = new GroupSum<>(new DoubleSummarizerBuilder());
        groupSum.setPublicContext(context);
        List<Object> employees = List.of(new Employee("A", 100.0, new Manager("secret")));
        assertThrows(JxlsException.class, () -> groupSum.sum("salary", employees));
        List<Object> rows = List.of(Map.of("salary", 100.0), Map.of("salary", 50.0));
        assertEquals(150.0, groupSum.sum("salary", rows), 0.0);
    }

    private Area capturingArea(List<Object> cells) {
        return (Area) Proxy.newProxyInstance(getClass().getClassLoader(), new Class<?>[] { Area.class },
                (proxy, method, args) -> {
                    if ("applyAt".equals(method.getName())) {
                        cells.add(((Context) args[1]).getVar(GridCommand.DATA_VAR));
                        return new Size(1, 1);
                    }
                    if ("getSize".equals(method.getName())) {
                        return new Size(1, 1);
                    }
                    Class<?> type = method.getReturnType();
                    if (type == boolean.class) {
                        return false;
                    }
                    if (type.isPrimitive()) {
                        return 0;
                    }
                    if (List.class.isAssignableFrom(type)) {
                        return List.of();
                    }
                    return null;
                });
    }

    private Context context(JxlsJexlPermissions permissions) {
        ExpressionEvaluatorContext evaluatorContext = new ExpressionEvaluatorContext(
                new ExpressionEvaluatorFactoryJexlImpl(false, true, permissions), null, null);
        return new ContextImpl(evaluatorContext, new HashMap<>(), null);
    }

    public static class Employee {
        private final String name;
        private final Double salary;
        private final Manager manager;
        private Map<String, String> attributes;

        public Employee(String name, Double salary, Manager manager) {
            this.name = name;
            this.salary = salary;
            this.manager = manager;
        }

        public String getName() {
            return name;
        }

        public Double getSalary() {
            return salary;
        }

        public Manager getManager() {
            return manager;
        }

        public Map<String, String> getAttributes() {
            return attributes;
        }

        public void setAttributes(Map<String, String> attributes) {
            this.attributes = attributes;
        }
    }

    public static class GermanEmployee {
        public String getStraße() {
            return "Hauptstraße";
        }
    }

    public static class Manager {
        private final String apiKey;

        public Manager(String apiKey) {
            this.apiKey = apiKey;
        }

        public String getApiKey() {
            return apiKey;
        }
    }
}
