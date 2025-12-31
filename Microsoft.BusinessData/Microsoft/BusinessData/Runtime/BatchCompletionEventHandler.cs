namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents a method that handles the batch completion event.</summary>
/// <param name="sender">The enumerator that raised this event.</param>
/// <param name="args">Arguments of the event.</param>
public delegate void BatchCompletionEventHandler(object sender, BatchCompletionEventArgs args);
