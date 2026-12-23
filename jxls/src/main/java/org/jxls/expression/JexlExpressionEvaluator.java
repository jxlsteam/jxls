package org.jxls.expression;

import java.util.HashMap;
import java.util.Map;

import org.apache.commons.jexl3.JexlBuilder;
import org.apache.commons.jexl3.JexlContext;
import org.apache.commons.jexl3.JexlEngine;
import org.apache.commons.jexl3.JexlExpression;
import org.apache.commons.jexl3.MapContext;

/**
 * JEXL based implementation of {@link ExpressionEvaluator} interface
 * @author Leonid Vysochyn
 */
public class JexlExpressionEvaluator implements ExpressionEvaluator {
    private final boolean silent;
    private final boolean strict;
    private final JxlsJexlPermissions permissions;
    private JexlExpression jexlExpression;
    private JexlContextFactory jexlContextFactory = context -> new MapContext(context);
    private static ThreadLocal<Map<JexlEngineConfig, JexlEngine>> jexlThreadLocal = new ThreadLocal<>() {
        @Override
        protected Map<JexlEngineConfig, JexlEngine> initialValue() {
            return new HashMap<>();
        }
    };
    private static final ThreadLocal<Map<JexlExpressionCacheKey, JexlExpression>> expressionMapThreadLocal = new ThreadLocal<>() {
        @Override
        protected Map<JexlExpressionCacheKey, JexlExpression> initialValue() {
            return new HashMap<>();
        }
    };

    public JexlExpressionEvaluator() {
        this(true, false);
    }

    public JexlExpressionEvaluator(final boolean silent, final boolean strict) {
        this(silent, strict, JxlsJexlPermissions.UNRESTRICTED);
    }
    
    public JexlExpressionEvaluator(boolean silent, boolean strict, JxlsJexlPermissions permissions) {
        this.silent = silent;
        this.strict = strict;
        this.permissions = permissions;
    }

    public JexlExpressionEvaluator(boolean silent, boolean strict, JxlsJexlPermissions permissions, String expression) {
        this(silent, strict, permissions);
        jexlExpression = getJexlEngine().createExpression(expression);
    }

    public JexlExpressionEvaluator(String expression) {
        this();
        jexlExpression = getJexlEngine().createExpression(expression);
    }

    @Override
    public Object evaluate(String expression, Map<String, Object> context) {
        JexlContext jexlContext = jexlContextFactory.create(context);
        try {
            JexlEngine engine = getJexlEngine();
            // The engine is cached per thread and configuration, so it is a key which is equal for equal configurations.
            JexlExpressionCacheKey key = new JexlExpressionCacheKey(engine, expression);
            Map<JexlExpressionCacheKey, JexlExpression> expressionMap = expressionMapThreadLocal.get();
            JexlExpression aJexlExpression = expressionMap.get(key);
            if (aJexlExpression == null) {
                aJexlExpression = engine.createExpression(expression);
                expressionMap.put(key, aJexlExpression);
            }
            return aJexlExpression.evaluate(jexlContext);
        } catch (Exception e) {
            throw new EvaluationException("An error occurred when evaluating expression " + expression, e);
            // JxlsLogger not needed here.
        }
    }

    @Override
    public Object evaluate(Map<String, Object> context) {
        JexlContext jexlContext = jexlContextFactory.create(context);
        try {
            return jexlExpression.evaluate(jexlContext);
        } catch (Exception e) {
            throw new EvaluationException("An error occurred when evaluating expression " + jexlExpression.getSourceText(), e);
            // JxlsLogger not needed here.
        }
    }

    public JexlExpression getJexlExpression() {
        return jexlExpression;
    }

    public void setJexlEngine(JexlEngine jexlEngine) {
        JexlEngineConfig key = key();
        Map<JexlEngineConfig, JexlEngine> map = jexlThreadLocal.get();
        map.put(key, jexlEngine);
    }

    public JexlEngine getJexlEngine() {
        JexlEngineConfig key = key();
        Map<JexlEngineConfig, JexlEngine> map = jexlThreadLocal.get();
        JexlEngine ret = map.get(key);
        if (ret == null) {
            ret = new JexlBuilder().silent(silent).strict(strict).permissions(permissions.getJexlPermissions()).create();
            map.put(key, ret);
        }
        return ret;
    }

    private JexlEngineConfig key() {
        // Not permissions.hashCode(): two unequal permission sets can have an equal hash and must not share an engine.
        return new JexlEngineConfig(silent, strict, permissions.getJexlPermissions());
    }

    @Override
    public String getExpression() {
        return jexlExpression == null ? null : jexlExpression.getSourceText();
    }

    /**
     * Clear expression cache for current thread
     */
    public static void clear() {
        expressionMapThreadLocal.get().clear();
        jexlThreadLocal.get().clear();
    }

    public JexlContextFactory getJexlContextFactory() {
        return jexlContextFactory;
    }

    public void setJexlContextFactory(JexlContextFactory jexlContextFactory) {
        this.jexlContextFactory = jexlContextFactory;
    }
}
