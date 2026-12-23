package org.jxls.expression;

import org.apache.commons.jexl3.introspection.JexlPermissions;

/**
 * The configuration of a {@link org.apache.commons.jexl3.JexlEngine} which jxls builds itself.
 * <p>Engines of an equal configuration are interchangeable, so this is used to cache engines and to stand for an
 * engine in a {@link JexlExpressionCacheKey}. The permissions are held as the {@link JexlPermissions} object which is
 * given to the engine, not as a value derived from it, because two configurations which differ in their permissions
 * must never share an engine or a compiled expression.</p>
 */
record JexlEngineConfig(boolean silent, boolean strict, JexlPermissions permissions) {
}
