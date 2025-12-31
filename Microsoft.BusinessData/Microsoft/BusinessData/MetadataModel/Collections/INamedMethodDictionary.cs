using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.Infrastructure.Collections;

namespace Microsoft.BusinessData.MetadataModel.Collections;

/// <summary>Represents the collection of named methods.</summary>
public interface INamedMethodDictionary : IReadOnlyNamedDictionary<IMethod>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyDictionary<string, IMethod>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<KeyValuePair<string, IMethod>>, IEnumerable<KeyValuePair<string, IMethod>>, IEnumerable
{
}
