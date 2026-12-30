package org.jxls.common;

import java.lang.reflect.Array;
import java.lang.reflect.InvocationTargetException;
import java.lang.reflect.Method;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import org.apache.commons.beanutils2.DynaBean;
import org.apache.commons.beanutils2.PropertyUtils;
import org.jxls.logging.JxlsLogger;

public class ObjectPropertyAccess {
    private static final String TEMP_VAR = "__jxls_property__";
    // A segment name can be any Map key or bean property name, so it may contain characters
    // which are not valid in an expression identifier, e.g. "order-no" or "straße". Only the
    // path separators are excluded here. Names which are not simple identifiers are written in
    // index form when the remaining path is evaluated, see evaluate().
    private static final Pattern SEGMENT = Pattern.compile("^([^.\\[\\]()]+)((?:\\[[0-9]+\\]|\\([^()]*\\))*)$");
    private static final Pattern SIMPLE_IDENTIFIER = Pattern.compile("^[A-Za-z_$][A-Za-z0-9_$]*$");
    private static final Pattern SUFFIX = Pattern.compile("\\[([0-9]+)\\]|\\(([^()]*)\\)");

    private ObjectPropertyAccess() {
    }

    /**
     * Dynamically sets an object property via reflection
     * @param obj -
     * @param propertyName -
     * @param propertyValue -
     */
    public static void setObjectProperty(Object obj, String propertyName, String propertyValue, JxlsLogger logger) {
        try {
            setObjectProperty(obj, propertyName, propertyValue);
        } catch (Exception e) {
            logger.handleSetObjectPropertyException(e, obj, propertyName, propertyValue);
        }
    }

    /**
     * Dynamically sets an object property via reflection
     * @param obj -
     * @param propertyName -
     * @param propertyValue -
     * @throws NoSuchMethodException -
     * @throws InvocationTargetException -
     * @throws IllegalAccessException -
     */
    public static void setObjectProperty(Object obj, String propertyName, String propertyValue)
            throws NoSuchMethodException, InvocationTargetException, IllegalAccessException {
        String name = "set" + Character.toUpperCase(propertyName.charAt(0)) + propertyName.substring(1);
        Method method = obj.getClass().getMethod(name, new Class[] { String.class });
        method.invoke(obj, propertyValue);
    }

    /**
     * Gets value of the passed object by the given property name.
     * @param obj Map, DynaBean or Java bean
     * @param propertyName -
     * @return value (can be null)
     */
    public static Object getObjectProperty(Object obj, String propertyName, JxlsLogger logger) {
        try {
            return getObjectProperty(obj, propertyName);
        } catch (Exception e) {
            logger.handleGetObjectPropertyException(e, obj, propertyName);
            return null;
        }
    }

    /**
     * Gets value of the passed object by the given property name.
     * @param obj Map, DynaBean or Java bean
     * @param propertyName -
     * @return value (can be null)
     * @throws NoSuchMethodException -
     * @throws InvocationTargetException -
     * @throws IllegalAccessException -
     */
    public static Object getObjectProperty(Object obj, String propertyName) throws NoSuchMethodException, InvocationTargetException, IllegalAccessException {
        if (obj instanceof Map<?, ?> map) { // Map access
            return map.get(propertyName);
        } else { // DynaBean or Java bean access
            return PropertyUtils.getProperty(obj, propertyName);
        }
    }

    /**
     * Gets a template-named property through the expression permissions of the context.
     * Map and DynaBean entries are read directly, as they are data containers supplied
     * by the application. As soon as the path crosses into a JavaBean, the remaining
     * path is evaluated with {@link PublicContext#evaluate(String)} so that restricted
     * permissions deny it in the same way as a cell expression. Mapped syntax such as
     * {@code address(city)} is translated to the equivalent index syntax for evaluation.
     * @param context context carrying the expression permissions, or null for the legacy direct access
     * @param obj Map, DynaBean or Java bean
     * @param propertyName property path named by the template
     * @return value (can be null)
     * @throws Exception if the property cannot be read or is denied by the expression permissions
     */
    public static Object getObjectProperty(PublicContext context, Object obj, String propertyName) throws Exception {
        return getObjectProperty(context, obj, propertyName, null);
    }

    public static Object getObjectProperty(PublicContext context, Object obj, String propertyName, String variableName) throws Exception {
        if (context == null) {
            return getObjectProperty(obj, propertyName);
        }
        if (obj == null || propertyName == null || propertyName.isBlank()) {
            return null;
        }
        if (obj instanceof Map<?, ?> map && map.containsKey(propertyName)) {
            return map.get(propertyName);
        }
        List<String> segments = splitPath(propertyName.trim());
        Object current = obj;
        for (int i = 0; i < segments.size(); i++) {
            if (current == null) {
                return null;
            }
            Matcher matcher = SEGMENT.matcher(segments.get(i));
            if (!matcher.matches()) {
                throw new IllegalArgumentException("Invalid property name: " + propertyName);
            }
            String name = matcher.group(1);
            String suffixes = matcher.group(2);
            Object before = current;
            if (current instanceof Map<?, ?> map) {
                if (!map.containsKey(name)) {
                    return null;
                }
                current = map.get(name);
            } else if (current instanceof DynaBean dynaBean) {
                current = dynaBean.get(name);
            } else if (isIndex(name) && (current instanceof List<?> || current.getClass().isArray())) {
                current = getIndex(current, Integer.parseInt(name));
            } else {
                return evaluate(context, before, segments, i, variableName);
            }
            if (!suffixes.isEmpty()) {
                if (current == null) {
                    return null;
                }
                if (current instanceof Map<?, ?> || current instanceof DynaBean || current instanceof List<?>
                        || current.getClass().isArray()) {
                    current = applySuffixes(current, suffixes);
                } else {
                    return evaluate(context, before, segments, i, variableName);
                }
            }
        }
        return current;
    }

    private static Object evaluate(PublicContext context, Object obj, List<String> segments, int from, String variableName) {
        String var = from == 0 && variableName != null && variableName.matches("[A-Za-z_$][A-Za-z0-9_$]*") ? variableName : TEMP_VAR;
        StringBuilder expression = new StringBuilder(var);
        for (int i = from; i < segments.size(); i++) {
            Matcher matcher = SEGMENT.matcher(segments.get(i));
            if (!matcher.matches()) {
                throw new IllegalArgumentException("Invalid property name: " + segments.get(i));
            }
            String name = matcher.group(1);
            if (isIndex(name)) {
                expression.append('[').append(name).append(']');
            } else if (SIMPLE_IDENTIFIER.matcher(name).matches()) {
                expression.append('.').append(name);
            } else {
                // e.g. a bean property with non-ASCII letters: index form keeps the name a
                // plain string literal, and the expression permissions still apply to the
                // property access itself.
                expression.append("['").append(escape(name)).append("']");
            }
            Matcher suffix = SUFFIX.matcher(matcher.group(2));
            while (suffix.find()) {
                if (suffix.group(1) != null) {
                    expression.append('[').append(suffix.group(1)).append(']');
                } else {
                    expression.append("['").append(escape(suffix.group(2))).append("']");
                }
            }
        }
        boolean existed = context.containsVar(var);
        Object oldValue = context.getVar(var);
        try {
            context.putVar(var, obj);
            return context.evaluate(expression.toString());
        } finally {
            if (existed) {
                context.putVar(var, oldValue);
            } else {
                context.removeVar(var);
            }
        }
    }

    private static Object applySuffixes(Object current, String suffixes) {
        Matcher suffix = SUFFIX.matcher(suffixes);
        while (suffix.find() && current != null) {
            if (suffix.group(1) != null) {
                int index = Integer.parseInt(suffix.group(1));
                if (current instanceof Map<?, ?> map) {
                    current = map.containsKey(suffix.group(1)) ? map.get(suffix.group(1)) : map.get(index);
                } else {
                    current = getIndex(current, index);
                }
            } else if (current instanceof Map<?, ?> map) {
                current = map.get(suffix.group(2));
            } else if (current instanceof DynaBean dynaBean) {
                current = dynaBean.get(suffix.group(2));
            } else {
                throw new IllegalArgumentException("Mapped property access is not supported on " + current.getClass().getName());
            }
        }
        return current;
    }

    private static Object getIndex(Object current, int index) {
        if (current instanceof List<?> list) {
            return list.get(index);
        }
        return Array.get(current, index);
    }

    private static boolean isIndex(String name) {
        return name.chars().allMatch(Character::isDigit);
    }

    private static String escape(String key) {
        return key.replace("\\", "\\\\").replace("'", "\\'");
    }

    private static List<String> splitPath(String propertyName) {
        List<String> segments = new ArrayList<>();
        int depth = 0;
        int start = 0;
        for (int i = 0; i < propertyName.length(); i++) {
            char c = propertyName.charAt(i);
            if (c == '(' || c == '[') {
                depth++;
            } else if (c == ')' || c == ']') {
                depth--;
            } else if (c == '.' && depth == 0) {
                segments.add(propertyName.substring(start, i));
                start = i + 1;
            }
        }
        segments.add(propertyName.substring(start));
        return segments;
    }
}
