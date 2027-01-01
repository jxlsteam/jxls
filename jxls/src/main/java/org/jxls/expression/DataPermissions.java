package org.jxls.expression;

import java.lang.reflect.Constructor;
import java.lang.reflect.Field;
import java.lang.reflect.Method;

import org.apache.commons.jexl3.introspection.JexlPermissions;

/**
 * Default permissions: an expression can read the data of the report, but it cannot reach the rest of the JVM.
 * <ul>
 * <li>Classes of the application and its libraries: all public methods and fields are allowed. Jxls does not know the
 * classes in the data map, and most templates only access properties of them.</li>
 * <li>Classes of the JDK: only what the given permissions allow.</li>
 * <li><code>new()</code> is not allowed. It accepts every class name, not only classes from the data map.</li>
 * </ul>
 */
class DataPermissions implements JexlPermissions {
    private final JexlPermissions jdk;

    /**
     * @param jdk permissions for the classes of the JDK and of JEXL
     */
    DataPermissions(JexlPermissions jdk) {
        this.jdk = jdk;
    }

    @Override
    public boolean allow(Class<?> clazz) {
        Class<?> type = clazz;
        while (type != null && type.isArray()) {
            type = type.getComponentType();
        }
        return validate(type) && (isData(type) || jdk.allow(clazz));
    }

    @Override
    public boolean allow(Constructor<?> constructor) {
        return false;
    }

    @Override
    public boolean allow(Field field) {
        return validate(field) && (isData(field.getDeclaringClass()) || jdk.allow(field));
    }

    @Override
    public boolean allow(Method method) {
        return validate(method) && (isData(method.getDeclaringClass()) || jdk.allow(method));
    }

    @Override
    public boolean allow(Package pack) {
        return jdk.allow(pack);
    }

    @Override
    public JexlPermissions compose(String... src) {
        return new DataPermissions(jdk.compose(src));
    }

    private static boolean isData(Class<?> clazz) {
        ClassLoader loader = clazz.getClassLoader();
        return loader != null && loader != ClassLoader.getPlatformClassLoader()
                && !clazz.getName().startsWith("org.apache.commons.jexl3.");
    }
}
