package org.jxls.expression;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertNotNull;
import static org.junit.Assert.assertNotSame;
import static org.junit.Assert.assertNull;
import static org.junit.Assert.assertSame;
import static org.junit.Assert.assertTrue;
import static org.junit.Assert.fail;

import java.util.HashMap;
import java.util.Map;

import org.apache.commons.jexl3.JexlEngine;
import org.apache.commons.jexl3.introspection.JexlPermissions;
import org.junit.Test;

/**
 * @author Leonid Vysochyn
 */
public class JexlExpressionEvaluatorTest {

    @Test
    public void simple2VarExpression() {
        String expression = "2 * x + y";
        Map<String, Object> vars = new HashMap<>();
        vars.put("x", Integer.valueOf(2));
        vars.put("y", Integer.valueOf(3));
        ExpressionEvaluator expressionEvaluator = new JexlExpressionEvaluator();
        Object result = expressionEvaluator.evaluate(expression, vars);
        assertNotNull(result);
        assertEquals("Simple 2-var expression evaluation result is wrong", "7", result.toString());
    }

    @Test
    public void shouldThrowEvaluationExceptionWhenError() {
        String expression = "2 * x + y )";
        Map<String, Object> vars = new HashMap<>();
        vars.put("x", Integer.valueOf(2));
        vars.put("y", Integer.valueOf(3));
        ExpressionEvaluator expressionEvaluator = new JexlExpressionEvaluator();
        try {
            expressionEvaluator.evaluate( expression, vars );
            fail("EvaluationException expected");
        } catch (EvaluationException expected) {
            assertTrue(expected.getMessage().contains("error"));
            assertTrue(expected.getMessage().contains(expression));
        }
    }

    @Test
    public void evaluateWhenVarIsNull() {
        String expression = "2*x + dummy.intValue";
        Map<String, Object> vars = new HashMap<>();
        vars.put("x", Integer.valueOf(2));
        vars.put("dummy", null);
        ExpressionEvaluator expressionEvaluator = new JexlExpressionEvaluator();
        Object result = expressionEvaluator.evaluate( expression , vars);
        assertEquals("Incorrect evaluation when a var is null", "4", result.toString());
    }
    
    @Test 
    public void evaluateWhenExpressionVarIsUndefined() {
        String expression = "dummy.intValue";
        Map<String, Object> vars = new HashMap<>();
        ExpressionEvaluator expressionEvaluator = new JexlExpressionEvaluator();
        Object result = expressionEvaluator.evaluate( expression, vars );
        assertNull(result);
    }

    @Test
    public void cachedExpressionMustNotBypassPermissions() {
        JexlExpressionEvaluator.clear();
        String expression = "dummy.strValue";
        Map<String, Object> vars = new HashMap<>();
        vars.put("dummy", new Dummy("secret", 7));

        Object allowed = new JexlExpressionEvaluator(false, true, JxlsJexlPermissions.UNRESTRICTED).evaluate(expression, vars);
        assertEquals("secret", allowed);

        try {
            Object denied = new JexlExpressionEvaluator(false, true, JxlsJexlPermissions.RESTRICTED).evaluate(expression, vars);
            fail("EvaluationException expected, but the restricted evaluator returned: " + denied);
        } catch (EvaluationException expected) {
            assertTrue(expected.getMessage().contains(expression));
        }
    }

    @Test
    public void permissionsWithAnEqualHashMustNotShareAnEngine() {
        JexlExpressionEvaluator.clear();
        // Two different permission sets. Their ids are derived from String.hashCode() and happen to be equal here,
        // which is why the engine cache must not be keyed by that id.
        JxlsJexlPermissions aa = new JxlsJexlPermissions("org.jxls.expression { Aa {} }");
        JxlsJexlPermissions bb = new JxlsJexlPermissions("org.jxls.expression { BB {} }");
        assertEquals(aa.hashCode(), bb.hashCode());

        JexlEngine aaEngine = new JexlExpressionEvaluator(false, true, aa).getJexlEngine();
        JexlEngine bbEngine = new JexlExpressionEvaluator(false, true, bb).getJexlEngine();
        assertNotSame(aaEngine, bbEngine);
    }

    @Test
    public void equalPermissionsMustShareAnEngine() {
        JexlExpressionEvaluator.clear();
        // The same permission source, built twice, as it happens when a caller creates a permission set per report.
        // JexlPermissions.parse() returns a new object each time, so the engine cache must not be keyed by that object.
        JxlsJexlPermissions first = new JxlsJexlPermissions("org.jxls.expression { Dummy {} }");
        JxlsJexlPermissions second = new JxlsJexlPermissions("org.jxls.expression { Dummy {} }");

        JexlEngine firstEngine = new JexlExpressionEvaluator(false, true, first).getJexlEngine();
        JexlEngine secondEngine = new JexlExpressionEvaluator(false, true, second).getJexlEngine();
        assertSame(firstEngine, secondEngine);
    }

    @Test
    public void subclassPermissionsMustNotShareAnEngine() {
        JexlExpressionEvaluator.clear();
        // Same constructor arguments, but getJexlPermissions() is overridden and the engines are therefore built
        // with different permissions. They must not share an engine, and with it no compiled expression.
        String src = "org.jxls.expression { Dummy {} }";
        JxlsJexlPermissions unrestricted = new OverriddenPermissions(JexlPermissions.UNRESTRICTED, src);
        JxlsJexlPermissions restricted = new OverriddenPermissions(JexlPermissions.RESTRICTED, src);
        assertEquals(unrestricted.hashCode(), restricted.hashCode());

        String expression = "dummy.strValue";
        Map<String, Object> vars = new HashMap<>();
        vars.put("dummy", new Dummy("secret", 7));
        assertEquals("secret", new JexlExpressionEvaluator(false, true, unrestricted).evaluate(expression, vars));

        try {
            Object denied = new JexlExpressionEvaluator(false, true, restricted).evaluate(expression, vars);
            fail("EvaluationException expected, but the restricted evaluator returned: " + denied);
        } catch (EvaluationException expected) {
            assertTrue(expected.getMessage().contains(expression));
        }
    }

    /** A subclass which decides the permissions itself instead of leaving them to the constructor arguments. */
    private static class OverriddenPermissions extends JxlsJexlPermissions {
        private final JexlPermissions effective;

        OverriddenPermissions(JexlPermissions effective, String... src) {
            super(src);
            this.effective = effective;
        }

        @Override
        public JexlPermissions getJexlPermissions() {
            return effective;
        }
    }
}
