package org.jxls.expression;

/**
 * Cache key for a compiled JEXL expression.
 * <p>A {@link org.apache.commons.jexl3.JexlExpression} is evaluated with the permissions of the
 * {@link org.apache.commons.jexl3.JexlEngine} that compiled it. An expression cache must therefore be keyed by the
 * expression text <i>and</i> by the engine, so that an expression compiled under one permission set is never handed
 * to an evaluator which is configured with another one.</p>
 * <p>engineKey stands for the engine. Use a value that is equal for engines of equal configuration, so that the
 * cache entry is still shared by evaluator instances which are configured the same way. If the configuration of an
 * engine is unknown, use the engine itself, which compares by identity.</p>
 */
record JexlExpressionCacheKey(Object engineKey, String expression) {
}
