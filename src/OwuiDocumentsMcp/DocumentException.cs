namespace OwuiDocumentsMcp;

/// <summary>Ein erwartetes Problem. Die Meldung geht an das Sprachmodell und sagt, wie es den Aufruf korrigiert.</summary>
public sealed class DocumentException(string message, Exception? inner = null) : Exception(message, inner);
