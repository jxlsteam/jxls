package org.jxls.expression;

/**
 * The configuration of a {@link org.apache.commons.jexl3.JexlEngine} which jxls builds itself.
 * <p>Engines of an equal configuration are interchangeable, so this is used to cache engines and to stand for an
 * engine in a {@link JexlExpressionCacheKey}. Two configurations which differ in their permissions must never share
 * an engine or a compiled expression, and two which are built from equal permissions should share both.</p>
 * @param permissionsKey {@link JxlsJexlPermissions#getCacheKey()}, or the
 *     {@link org.apache.commons.jexl3.introspection.JexlPermissions} object itself if it is all that is known
 */
record JexlEngineConfig(boolean silent, boolean strict, Object permissionsKey) {
}
