using System;
using System.Collections;
using System.Collections.Generic;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents an enumerator interface that allows reading elements from collections or streams. </summary>
public interface IEntityInstanceEnumerator : IEnumerator<IEntityInstance>, IDisposable, IEnumerator, ICloseable
{
	/// <summary>Retrieves the SharedEntityState object for the external items in the enumerator. </summary>
	/// <returns>The SharedEntityState object</returns>
	ISharedEntityState SharedEntityState { get; }
}
