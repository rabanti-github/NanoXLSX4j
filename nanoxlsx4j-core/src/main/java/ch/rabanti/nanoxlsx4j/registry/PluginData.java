package ch.rabanti.nanoxlsx4j.registry;

/**
 * In-memory data associated with a workbook and keyed by plug-in identifier. Entries are never written to the workbook
 * file.
 */
public interface PluginData {

    /**
     * Stores a value for a plug-in, replacing any previous value with the same identifiers.
     *
     * @param pluginId   plug-in identifier
     * @param valueId    value identifier within the plug-in
     * @param value      value to store
     * @param persistent whether the value survives temporary-data cleanup
     */
    void setData(String pluginId, int valueId, Object value, boolean persistent);

    /**
     * Stores a workbook-wide value under a named key for a plug-in.
     *
     * @param pluginId   plug-in identifier
     * @param valueId    value identifier within the plug-in
     * @param value      value to store
     * @param persistent whether the value survives temporary-data cleanup
     */
    void setData(String pluginId, String valueId, Object value, boolean persistent);

    /**
     * Stores a temporary value for an indexed entity.
     *
     * @param pluginId plug-in identifier
     * @param entityId entity index, such as a worksheet index
     * @param valueId  value identifier, such as a cell address
     * @param value    value to store
     */
    default void setData(String pluginId, int entityId, String valueId, Object value) {
        setData(pluginId, entityId, valueId, value, false);
    }

    /**
     * Stores a value for an indexed entity.
     *
     * @param pluginId   plug-in identifier
     * @param entityId   entity index, such as a worksheet index
     * @param valueId    value identifier, such as a cell address
     * @param value      value to store
     * @param persistent whether the value survives temporary-data cleanup
     */
    void setData(String pluginId, int entityId, String valueId, Object value, boolean persistent);

    /**
     * Retrieves a stored value as the requested type.
     *
     * @param pluginId plug-in identifier
     * @param valueId  value identifier within the plug-in
     * @param type     requested value type
     * @param <T>      requested value type
     * @return the value, or {@code null} if absent or of a different type
     */
    <T> T getData(String pluginId, int valueId, Class<T> type);

    /**
     * Retrieves a workbook-wide value under a named key.
     *
     * @param pluginId plug-in identifier
     * @param valueId  value identifier within the plug-in
     * @param type     requested value type
     * @param <T>      requested value type
     * @return the value, or {@code null} if absent or of a different type
     */
    <T> T getData(String pluginId, String valueId, Class<T> type);

    /**
     * Retrieves a value for a named entity. For example, the identifier {@code "1"} also matches values stored with the
     * integer entity index {@code 1}.
     *
     * @param pluginId plug-in identifier
     * @param entityId entity identifier
     * @param valueId  value identifier, such as a cell address
     * @param type     requested value type
     * @param <T>      requested value type
     * @return the value, or {@code null} if absent or of a different type
     */
    <T> T getData(String pluginId, String entityId, String valueId, Class<T> type);

    /**
     * Retrieves a value for an indexed entity as the requested type.
     *
     * @param pluginId plug-in identifier
     * @param entityId entity index, such as a worksheet index
     * @param valueId  value identifier, such as a cell address
     * @param type     requested value type
     * @param <T>      requested value type
     * @return the value, or {@code null} if absent or of a different type
     */
    <T> T getData(String pluginId, int entityId, String valueId, Class<T> type);
}
