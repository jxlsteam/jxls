package org.jxls.expression;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertNotNull;
import static org.junit.Assert.assertNotSame;
import static org.junit.Assert.assertNull;
import static org.junit.Assert.assertTrue;
import static org.junit.Assert.fail;

import java.util.HashMap;
import java.util.Map;

import org.apache.commons.jexl3.JexlEngine;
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
}
