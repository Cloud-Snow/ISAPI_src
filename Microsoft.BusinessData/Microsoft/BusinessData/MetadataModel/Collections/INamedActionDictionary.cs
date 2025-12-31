using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.Infrastructure.Collections;

namespace Microsoft.BusinessData.MetadataModel.Collections;

/// <summary>Represents the collection of named actions.</summary>
public interface INamedActionDictionary : IReadOnlyNamedDictionary<IAction>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyDictionary<string, IAction>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<KeyValuePair<string, IAction>>, IEnumerable<KeyValuePair<string, IAction>>, IEnumerable
{
}
