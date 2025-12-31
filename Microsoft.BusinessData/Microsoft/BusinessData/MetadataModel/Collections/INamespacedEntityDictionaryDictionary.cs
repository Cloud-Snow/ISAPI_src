using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.Infrastructure.Collections;

namespace Microsoft.BusinessData.MetadataModel.Collections;

/// <summary>Represents the collection of the entities of this line-of-business system.</summary>
public interface INamespacedEntityDictionaryDictionary : IReadOnlyNamedDictionary<INamedEntityDictionary>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyDictionary<string, INamedEntityDictionary>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<KeyValuePair<string, INamedEntityDictionary>>, IEnumerable<KeyValuePair<string, INamedEntityDictionary>>, IEnumerable<IEntity>, IEnumerable
{
	/// <summary>Gets the number of entities in the collection.</summary>
	/// <returns>The number of entities in the collection.</returns>
	int EntityCount { get; }

	/// <summary>Gets an enumerator to the entity collection.</summary>
	/// <returns>An enumerator to the entity collection.</returns>
	new IEnumerator<IEntity> GetEnumerator();
}
