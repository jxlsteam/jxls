package org.jxls.expression;

import java.util.List;

import org.apache.commons.jexl3.introspection.JexlPermissions;

public class JxlsJexlPermissions {
    public static final JxlsJexlPermissions UNRESTRICTED = new JxlsJexlPermissions(0);
    public static final JxlsJexlPermissions   RESTRICTED = new JxlsJexlPermissions(1);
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
    
    private JxlsJexlPermissions(int type) {
        jexlPermissions = type == 0 ? JexlPermissions.UNRESTRICTED : JexlPermissions.RESTRICTED;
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
