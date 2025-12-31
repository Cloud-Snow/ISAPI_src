using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.Infrastructure.Collections;

namespace Microsoft.BusinessData.MetadataModel.Collections;

/// <summary>Represents the collection of parameters of a method.</summary>
public interface IParameterCollection : Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<IParameter>, IEnumerable<IParameter>, IEnumerable
{
}
