package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.exceptions.PluginLoadingException;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginInlineWriteProcessor;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginInlineWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.WriteContext;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;
import ch.rabanti.nanoxlsx4j.registry.PluginProvider;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlElement;

class WriterPluginHandler {

    private WriterPluginHandler() {
        // Do not instantiate
    }

    /**
     * Method to handle in-line queue plug-ins of a specific writer plug-in
     *
     * @param rootElement Reference to the root element of the base writer plug-in
     * @param workbook    Workbook reference
     * @param queueUuid   UUID of the in-line plug-in
     */
    static void handleInlineQueuePlugins(XmlElement rootElement, Workbook workbook, String queueUuid) {
        handleInlineQueuePlugins(rootElement, workbook, queueUuid, null);
    }

    /**
     * Method to handle in-line queue plug-ins of a specific writer plug-in
     *
     * @param rootElement Reference to the root element of the base writer plug-in
     * @param workbook    Workbook reference
     * @param queueUuid   UUID of the in-line plug-in
     * @param index       Optional index, e.g. for worksheet identification
     */
    static void handleInlineQueuePlugins(
            XmlElement rootElement, Workbook workbook, String queueUuid, Integer index) {
        for (PluginLoader.QueuePlugin<PluginInlineWriter> queuePlugin
                : PluginLoader.getQueuePlugins(queueUuid, PluginInlineWriter.class)) {
            PluginInlineWriter queueWriter = queuePlugin.plugin();
            queueWriter.init(rootElement, workbook, index);
            queueWriter.execute();
        }
    }

    /**
     * Method to handle in-line queue processor plug-ins of a specific processor plug-in
     *
     * @param context   Write context
     * @param queueUuid UUID of the in-line plug-in
     */
    static void handleInlineQueueProcessorPlugins(WriteContext context, String queueUuid) {
        for (PluginLoader.QueuePlugin<PluginInlineWriteProcessor> queuePlugin
                : PluginLoader.getQueuePlugins(queueUuid, PluginInlineWriteProcessor.class)) {
            PluginInlineWriteProcessor queueProcessor = queuePlugin.plugin();
            queueProcessor.init(context);
            queueProcessor.execute();
        }
    }

    static <T> T resolvePlugin(String pluginUuid, Class<T> requestedType, T fallback) {
        if (!(fallback instanceof PluginProvider fallbackProvider)) {
            throw new IllegalArgumentException("Fallback must implement PluginProvider");
        }
        PluginProvider resolved = PluginLoader.getPlugin(
                pluginUuid, PluginProvider.class, fallbackProvider);
        if (!requestedType.isInstance(resolved)) {
            throw new PluginLoadingException("Plug-in " + resolved.getClass().getName()
                    + " registered for " + pluginUuid + " does not implement " + requestedType.getName());
        }
        return requestedType.cast(resolved);
    }

}
