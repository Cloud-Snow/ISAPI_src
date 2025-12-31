using System;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents a class that provides event arguments for the <see cref="T:Microsoft.BusinessData.Runtime.BatchCompletionEventHandler" /> class.</summary>
public abstract class BatchCompletionEventArgs : EventArgs
{
	/// <summary>Gets or sets whether the enumerator invokes the function to get another batch of EntityInstances.</summary>
	/// <returns>Returns <see cref="T:System.Boolean" />.true if the enumerator invokes the function, otherwise, false.</returns>
	public abstract bool AdvanceToNextBatch { get; set; }

	/// <summary>Determines whether the enumeration has more batches.</summary>
	/// <returns>Returns <see cref="T:System.Boolean" />.true if the enumeration has more batches; otherwise, false.</returns>
	public abstract bool HasMoreBatches { get; }

	/// <summary>Constructs a new instance of the class.</summary>
	protected BatchCompletionEventArgs()
	{
	}
}
