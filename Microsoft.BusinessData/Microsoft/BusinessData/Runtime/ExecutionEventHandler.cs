namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents the execution event handler.</summary>
/// <param name="context">The context of the execution.</param>
/// <param name="executingMethod">The method to execute.</param>
public delegate void ExecutionEventHandler(IExecutionContext context, IExecutionInfo executingMethod);
