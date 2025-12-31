using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.Infrastructure.Collections;

namespace Microsoft.BusinessData.MetadataModel.Collections;

/// <summary>Represents the collection of the data classes of a line-of-business (LOB) system.</summary>
public interface INamespacedDataClassDictionaryDictionary : IReadOnlyNamedDictionary<INamedDataClassDictionary>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyDictionary<string, INamedDataClassDictionary>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<KeyValuePair<string, INamedDataClassDictionary>>, IEnumerable<KeyValuePair<string, INamedDataClassDictionary>>, IEnumerable<IDataClass>, IEnumerable
{
	/// <summary>Gets an enumerator of entities in this dictionary.</summary>
	/// <returns>An enumerator of entities in this dictionary.</returns>
	new IEnumerator<IDataClass> GetEnumerator();
}
