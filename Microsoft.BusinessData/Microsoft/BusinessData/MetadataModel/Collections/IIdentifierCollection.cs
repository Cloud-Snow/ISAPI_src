using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.Infrastructure.Collections;

namespace Microsoft.BusinessData.MetadataModel.Collections;

/// <summary>Represents the collection of identifiers.</summary>
public interface IIdentifierCollection : Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<IIdentifier>, IEnumerable<IIdentifier>, IEnumerable
{
}
