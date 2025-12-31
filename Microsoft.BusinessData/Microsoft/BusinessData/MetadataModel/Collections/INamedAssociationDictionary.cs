using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.Infrastructure.Collections;

namespace Microsoft.BusinessData.MetadataModel.Collections;

/// <summary>Represents the collection of named associations.</summary>
public interface INamedAssociationDictionary : IReadOnlyNamedDictionary<IAssociation>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyDictionary<string, IAssociation>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<KeyValuePair<string, IAssociation>>, IEnumerable<KeyValuePair<string, IAssociation>>, IEnumerable
{
}
