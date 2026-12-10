package org.jxls.expression;

import org.apache.commons.jexl3.JexlEngine;
import org.apache.commons.jexl3.JexlExpression;

/**
 * A compiled JEXL expression together with the {@link JexlEngine} that compiled it.
 * <p>A {@link JexlExpression} is evaluated with the permissions of its creating engine. Expression caches therefore
 * have to keep the engine so that a cache entry is only reused by an evaluator using the very same engine.</p>
 */
record CachedJexlExpression(JexlEngine engine, JexlExpression expression) {
}
