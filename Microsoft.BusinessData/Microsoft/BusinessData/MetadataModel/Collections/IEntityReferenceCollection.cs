using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.Infrastructure.Collections;

namespace Microsoft.BusinessData.MetadataModel.Collections;

/// <summary>Represents a collection of IEntityReference objects.</summary>
public interface IEntityReferenceCollection : Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<IEntityReference>, IEnumerable<IEntityReference>, IEnumerable
{
	/// <summary>Gets the entity reference with the given namespace and name.</summary>
	/// <returns>A reference with the given namespace and name.</returns>
	/// <param name="namespace">The namespace of the reference.</param>
	/// <param name="name">The name of the reference.</param>
	IEntityReference this[string @namespace, string name] { get; }
}
