using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.Infrastructure.Collections;

namespace Microsoft.BusinessData.MetadataModel.Collections;

/// <summary>Represents the collection of named association groups.</summary>
public interface INamedAssociationGroupDictionary : IReadOnlyNamedDictionary<IAssociationGroup>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyDictionary<string, IAssociationGroup>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<KeyValuePair<string, IAssociationGroup>>, IEnumerable<KeyValuePair<string, IAssociationGroup>>, IEnumerable
{
}
