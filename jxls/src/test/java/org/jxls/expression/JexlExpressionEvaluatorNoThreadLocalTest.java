package org.jxls.expression;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertNotNull;
import static org.junit.Assert.assertNull;
import static org.junit.Assert.assertTrue;
import static org.junit.Assert.fail;

import java.util.HashMap;
import java.util.Map;

import org.apache.commons.jexl3.JexlBuilder;
import org.apache.commons.jexl3.introspection.JexlPermissions;
import org.junit.Test;

/**
 * @author Leonid Vysochyn
 */
public class JexlExpressionEvaluatorNoThreadLocalTest {

    @Test
    public void simple2VarExpression() {
        String expression = "2 * x + y";
        Map<String, Object> vars = new HashMap<>();
        vars.put("x", Integer.valueOf(2));
        vars.put("y", Integer.valueOf(3));
        ExpressionEvaluator expressionEvaluator = new JexlExpressionEvaluatorNoThreadLocal();
        Object result = expressionEvaluator.evaluate( expression, vars );
        assertNotNull( result );
        assertEquals( "Simple 2-var expression evaluation result is wrong", "7", result.toString());
    }

    @Test
    public void shouldThrowEvaluationExceptionWhenError() {
        String expression = "2 * x + y )";
        Map<String, Object> vars = new HashMap<>();
        vars.put("x", Integer.valueOf(2));
        vars.put("y", Integer.valueOf(3));
        ExpressionEvaluator expressionEvaluator = new JexlExpressionEvaluatorNoThreadLocal();
        try {
            expressionEvaluator.evaluate(expression, vars);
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
        ExpressionEvaluator expressionEvaluator = new JexlExpressionEvaluatorNoThreadLocal();
        Object result = expressionEvaluator.evaluate( expression , vars);
        assertEquals("Incorrect evaluation when a var is null", "4", result.toString());
    }
    
    @Test 
    public void evaluateWhenExpressionVarIsUndefined() {
        String expression = "dummy.intValue";
        Map<String, Object> vars = new HashMap<>();
        ExpressionEvaluator expressionEvaluator = new JexlExpressionEvaluatorNoThreadLocal();
        Object result = expressionEvaluator.evaluate( expression, vars );
        assertNull(result);
    }

    @Test
    public void cachedExpressionMustNotBypassPermissions() {
        JexlExpressionEvaluatorNoThreadLocal.clear();
        String expression = "dummy.strValue";
        Map<String, Object> vars = new HashMap<>();
        vars.put("dummy", new Dummy("secret", 7));

        Object allowed = new JexlExpressionEvaluatorNoThreadLocal(false, true, JxlsJexlPermissions.UNRESTRICTED).evaluate(expression, vars);
        assertEquals("secret", allowed);

        try {
            Object denied = new JexlExpressionEvaluatorNoThreadLocal(false, true, JxlsJexlPermissions.RESTRICTED).evaluate(expression, vars);
            fail("EvaluationException expected, but the restricted evaluator returned: " + denied);
        } catch (EvaluationException expected) {
            assertTrue(expected.getMessage().contains(expression));
        }
    }

    @Test
    public void equallyConfiguredEvaluatorsShareCachedExpression() {
        JexlExpressionEvaluatorNoThreadLocal.clear();
        String expression = "2 * x + y";
        Map<String, Object> vars = new HashMap<>();
        vars.put("x", Integer.valueOf(2));
        vars.put("y", Integer.valueOf(3));

        new JexlExpressionEvaluatorNoThreadLocal(true, false, JxlsJexlPermissions.UNRESTRICTED).evaluate(expression, vars);
        assertEquals(1, JexlExpressionEvaluatorNoThreadLocal.getExpressionCacheSize());

        // Another instance builds another engine, but of equal configuration, so the cached expression must be reused.
        new JexlExpressionEvaluatorNoThreadLocal(true, false, JxlsJexlPermissions.UNRESTRICTED).evaluate(expression, vars);
        assertEquals(1, JexlExpressionEvaluatorNoThreadLocal.getExpressionCacheSize());

        // Another permission set must get its own entry.
        new JexlExpressionEvaluatorNoThreadLocal(true, false, JxlsJexlPermissions.RESTRICTED).evaluate(expression, vars);
        assertEquals(2, JexlExpressionEvaluatorNoThreadLocal.getExpressionCacheSize());
    }

    @Test
    public void equalPermissionsShareCachedExpression() {
        JexlExpressionEvaluatorNoThreadLocal.clear();
        String expression = "2 * x + y";
        Map<String, Object> vars = new HashMap<>();
        vars.put("x", Integer.valueOf(2));
        vars.put("y", Integer.valueOf(3));
        String src = "org.jxls.expression { Dummy {} }";

        new JexlExpressionEvaluatorNoThreadLocal(true, false, new JxlsJexlPermissions(src)).evaluate(expression, vars);
        assertEquals(1, JexlExpressionEvaluatorNoThreadLocal.getExpressionCacheSize());

        // A permission set built from the same source again must reuse the entry, otherwise a caller which creates
        // its permissions per report fills this static map with one entry per report.
        new JexlExpressionEvaluatorNoThreadLocal(true, false, new JxlsJexlPermissions(src)).evaluate(expression, vars);
        assertEquals(1, JexlExpressionEvaluatorNoThreadLocal.getExpressionCacheSize());

        // Another source must still get its own entry.
        new JexlExpressionEvaluatorNoThreadLocal(true, false, new JxlsJexlPermissions("org.jxls.expression { Other {} }"))
                .evaluate(expression, vars);
        assertEquals(2, JexlExpressionEvaluatorNoThreadLocal.getExpressionCacheSize());
    }

    @Test
    public void setJexlEngineMustNotReuseAnExpressionOfAnotherEngine() {
        JexlExpressionEvaluatorNoThreadLocal.clear();
        String expression = "dummy.strValue";
        Map<String, Object> vars = new HashMap<>();
        vars.put("dummy", new Dummy("secret", 7));

        Object allowed = new JexlExpressionEvaluatorNoThreadLocal(false, true, JxlsJexlPermissions.UNRESTRICTED).evaluate(expression, vars);
        assertEquals("secret", allowed);

        JexlExpressionEvaluatorNoThreadLocal evaluator = new JexlExpressionEvaluatorNoThreadLocal(false, true, JxlsJexlPermissions.UNRESTRICTED);
        evaluator.setJexlEngine(new JexlBuilder().silent(false).strict(true).permissions(JexlPermissions.RESTRICTED).create());
        try {
            Object denied = evaluator.evaluate(expression, vars);
            fail("EvaluationException expected, but the restricted engine returned: " + denied);
        } catch (EvaluationException expected) {
            assertTrue(expected.getMessage().contains(expression));
        }
    }

    @Test
    public void subclassPermissionsMustNotShareCachedExpression() {
        JexlExpressionEvaluatorNoThreadLocal.clear();
        // Same constructor arguments, but getJexlPermissions() is overridden and the engines are therefore built
        // with different permissions, so the compiled expression must not be shared.
        String src = "org.jxls.expression { Dummy {} }";
        String expression = "dummy.strValue";
        Map<String, Object> vars = new HashMap<>();
        vars.put("dummy", new Dummy("secret", 7));

        Object allowed = new JexlExpressionEvaluatorNoThreadLocal(false, true,
                new OverriddenPermissions(JexlPermissions.UNRESTRICTED, src)).evaluate(expression, vars);
        assertEquals("secret", allowed);

        try {
            Object denied = new JexlExpressionEvaluatorNoThreadLocal(false, true,
                    new OverriddenPermissions(JexlPermissions.RESTRICTED, src)).evaluate(expression, vars);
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
