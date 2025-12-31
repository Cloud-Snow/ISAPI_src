using System;
using System.Collections;
using System.Collections.Generic;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Defines properties and events that control batching.</summary>
public interface IBatchableEntityInstanceEnumerator : IEntityInstanceEnumerator, IEnumerator<IEntityInstance>, IDisposable, IEnumerator, ICloseable
{
	/// <summary>Retrieves the collection of filters.</summary>
	/// <returns>The collection of filters.</returns>
	IFilterCollection Filters { get; }

	/// <summary>Checks to see if batching is enabled.</summary>
	/// <returns>true if enabled; otherwise, false.</returns>
	bool IsBatchingEnabled { get; set; }

	/// <summary>Represents the event of batch completion.</summary>
	event BatchCompletionEventHandler OnBatchCompletion;
}
