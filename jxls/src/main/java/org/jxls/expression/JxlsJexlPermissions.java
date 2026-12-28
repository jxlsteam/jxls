package org.jxls.expression;

import java.util.List;

import org.apache.commons.jexl3.JexlBuilder;
import org.apache.commons.jexl3.JexlFeatures;
import org.apache.commons.jexl3.introspection.JexlPermissions;

public class JxlsJexlPermissions {
    /** Expressions can access everything, for example start programs. Use it only if you trust the authors of all templates. */
    public static final JxlsJexlPermissions UNRESTRICTED = new JxlsJexlPermissions(JexlPermissions.UNRESTRICTED);
    /** JEXL's own restricted set. The properties of application classes are not accessible. */
    public static final JxlsJexlPermissions   RESTRICTED = new JxlsJexlPermissions(JexlPermissions.RESTRICTED);
    /**
     * Expressions can access the objects in the data map and the usual JDK value classes and collections. They cannot
     * use <code>new()</code>, {@link Class}, {@link Runtime}, files or the network.
     */
    public static final JxlsJexlPermissions      DEFAULT = new JxlsJexlPermissions(new DataPermissions(
            JexlPermissions.RESTRICTED.compose("java.time.*", "java.sql.*",
                    "java.sql { Connection {} Statement {} PreparedStatement {} CallableStatement {} DriverManager {} }")));
    private final int id;
    private final JexlPermissions jexlPermissions;
    private final Object cacheKey;
    
    public JxlsJexlPermissions(String ...src) {
        String sum = ""; // no StringBuilder!
        for (String line : src) {
            sum += "" + line.hashCode();
        }
        id = sum.hashCode();
        jexlPermissions = JexlPermissions.parse(src);
        // A subclass can override getJexlPermissions(), so for one the arguments do not describe the effective
        // permissions and only this instance can stand for them.
        cacheKey = getClass() == JxlsJexlPermissions.class ? List.of(src) : new Object();
    }
    
    private JxlsJexlPermissions(JexlPermissions permissions) {
        jexlPermissions = permissions;
        id = jexlPermissions.hashCode();
        cacheKey = jexlPermissions;
    }
    
    @Override
    public int hashCode() {
        return id;
    }
    
    @Override
    public boolean equals(Object o) {
        return o instanceof JxlsJexlPermissions p && p.id == id;
    }
    
    public JexlPermissions getJexlPermissions() {
        return jexlPermissions;
    }

    /**
     * INTERNAL
     * @return builder for an engine with these permissions
     */
    JexlBuilder createJexlBuilder() {
        JexlBuilder builder = new JexlBuilder().permissions(getJexlPermissions());
        if (this == DEFAULT) {
            // Both accept class names, so an expression could use classes that are not in the data map.
            builder.features(JexlFeatures.createDefault().newInstance(false).pragma(false));
        }
        return builder;
    }

    /**
     * INTERNAL, for caching engines and compiled expressions.
     * <p>{@link JexlPermissions#parse(String...)} returns a new object for every call and such objects compare by
     * identity, so the permissions object itself cannot tell two equal permission sets apart from two different ones.
     * This key can: it is equal for permissions which are built from an equal source, and unequal otherwise. It is not
     * {@link #hashCode()}, because that is a hash and two different sources can share one.</p>
     * <p>An instance of a subclass gets a key of its own, because {@link #getJexlPermissions()} can be overridden and
     * the constructor arguments then say nothing about the permissions the engine is actually built with. Such an
     * instance therefore shares no engine and no compiled expression with another one.</p>
     * @return a value which stands for these permissions in a cache key
     */
    Object getCacheKey() {
        return cacheKey;
    }
}
