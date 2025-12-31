using System.Collections.Generic;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents the collection of external content type instances.</summary>
public sealed class EntityInstanceReferenceCollection : List<EntityInstanceReference>
{
	/// <summary>Constructs a new instance of the class.</summary>
	public EntityInstanceReferenceCollection()
	{
	}

	/// <summary>Constructs a new instance of the class with a specified initial capacity.</summary>
	/// <param name="capacity">The initial capacity.</param>
	public EntityInstanceReferenceCollection(int capacity)
		: base(capacity)
	{
	}
}
