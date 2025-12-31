using System;
using System.Collections.Generic;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents the collection of external content type instances.</summary>
[Serializable]
public sealed class EntityInstanceCollection : List<IEntityInstance>
{
	/// <summary>Constructs a new instance of the collection class.</summary>
	public EntityInstanceCollection()
	{
	}

	/// <summary>Constructs a new instance of the collection class with initial capacity.</summary>
	/// <param name="capacity">The initial capacity.</param>
	public EntityInstanceCollection(int capacity)
		: base(capacity)
	{
	}
}
