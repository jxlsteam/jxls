package org.jxls.expression;

import java.util.Map;
import java.util.concurrent.ConcurrentHashMap;

import org.apache.commons.jexl3.JexlBuilder;
import org.apache.commons.jexl3.JexlContext;
import org.apache.commons.jexl3.JexlEngine;
import org.apache.commons.jexl3.JexlExpression;
import org.apache.commons.jexl3.MapContext;
import org.apache.commons.jexl3.introspection.JexlPermissions;

/**
 * This is an implementation of {@link ExpressionEvaluator} without using {@link ThreadLocal}.
 * See issue B054 for more detail about the reason for it.
 * 
 * @author Leonid Vysochyn
 */
public class JexlExpressionEvaluatorNoThreadLocal implements ExpressionEvaluator {
    private static final Map<JexlExpressionCacheKey, JexlExpression> expressionMap = new ConcurrentHashMap<>();
    private JexlExpression jexlExpression;
    private JexlContextFactory jexlContextFactory = context -> new MapContext(context);
    /** Engine and its cache key, written and read as one so that both always belong together. */
    private volatile Engine engine;

    public JexlExpressionEvaluatorNoThreadLocal() {
        this(true, false);
    }

    public JexlExpressionEvaluatorNoThreadLocal(boolean silent, boolean strict) {
        this(silent, strict, JxlsJexlPermissions.UNRESTRICTED);
    }

    public JexlExpressionEvaluatorNoThreadLocal(boolean silent, boolean strict, JxlsJexlPermissions permissions) {
        this(silent, strict, permissions.getJexlPermissions(), permissions.getCacheKey());
    }

    public JexlExpressionEvaluatorNoThreadLocal(boolean silent, boolean strict, JexlPermissions jexlPermissions) {
        // The permissions object is all that is known here, so it stands for itself and compares by identity.
        this(silent, strict, jexlPermissions, jexlPermissions);
    }

    private JexlExpressionEvaluatorNoThreadLocal(boolean silent, boolean strict, JexlPermissions jexlPermissions, Object permissionsKey) {
        engine = new Engine(new JexlBuilder().silent(silent).strict(strict).permissions(jexlPermissions).create(),
                new JexlEngineConfig(silent, strict, permissionsKey));
    }

    public JexlExpressionEvaluatorNoThreadLocal(boolean silent, boolean strict, JxlsJexlPermissions permissions, String expression) {
        this(silent, strict, permissions);
        jexlExpression = engine.jexl().createExpression(expression);
    }

    public JexlExpressionEvaluatorNoThreadLocal(String expression) {
        this();
        jexlExpression = engine.jexl().createExpression(expression);
    }

    @Override
    public Object evaluate(String expression, Map<String, Object> context) {
        JexlContext jexlContext = jexlContextFactory.create(context);
        try {
            Engine currentEngine = engine; // one read, so key and compiling engine cannot drift apart
            JexlExpressionCacheKey key = new JexlExpressionCacheKey(currentEngine.cacheKey(), expression);
            JexlExpression aJexlExpression = expressionMap.get(key);
            if (aJexlExpression == null) {
                aJexlExpression = currentEngine.jexl().createExpression(expression);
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

    public void setJexlEngine(final JexlEngine jexlEngine) {
        // The configuration is unknown here, so the engine itself is the key and compares by identity.
        engine = new Engine(jexlEngine, jexlEngine);
    }

    public JexlEngine getJexlEngine() {
        return engine.jexl();
    }

    @Override
    public String getExpression() {
        return jexlExpression == null ? null : jexlExpression.getSourceText();
    }
    
    /**
     * Clear expression cache
     */
    public static void clear() {
        expressionMap.clear();
    }

    /**
     * INTERNAL, for testing
     * @return number of entries in the expression cache
     */
    static int getExpressionCacheSize() {
        return expressionMap.size();
    }

    public JexlContextFactory getJexlContextFactory() {
        return jexlContextFactory;
    }

    public void setJexlContextFactory(JexlContextFactory jexlContextFactory) {
        this.jexlContextFactory = jexlContextFactory;
    }

    /**
     * A {@link JexlEngine} together with the cache key which stands for it, see {@link JexlExpressionCacheKey}.
     * @param jexl engine
     * @param cacheKey a {@link JexlEngineConfig} for an engine built by this class, else the engine itself
     */
    private record Engine(JexlEngine jexl, Object cacheKey) {
    }
}
