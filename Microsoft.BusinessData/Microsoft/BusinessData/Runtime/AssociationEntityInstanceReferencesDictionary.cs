using System.Collections.Generic;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents a dictionary with associations as a key, and entity instance reference collection as a value.</summary>
public sealed class AssociationEntityInstanceReferencesDictionary : Dictionary<IAssociation, EntityInstanceReferenceCollection>
{
	/// <summary>Constructs a new instance of the class.</summary>
	public AssociationEntityInstanceReferencesDictionary()
	{
	}

	/// <summary>Constructs a new instance of the class with initial capacity.</summary>
	/// <param name="capacity">The size of the initial dictionary.</param>
	public AssociationEntityInstanceReferencesDictionary(int capacity)
		: base(capacity)
	{
	}
}
