using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents a dictionary with associations as key and entity instance collection as value.</summary>
[Serializable]
public sealed class AssociationEntityInstancesDictionary : Dictionary<IAssociation, EntityInstanceCollection>
{
	/// <summary>Constructs a new instance of the class.</summary>
	public AssociationEntityInstancesDictionary()
	{
	}

	/// <summary>Initializes a new instance of the class with an initial capacity.</summary>
	/// <param name="capacity">Size of the initial dictionary.</param>
	public AssociationEntityInstancesDictionary(int capacity)
		: base(capacity)
	{
	}

	private AssociationEntityInstancesDictionary(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
