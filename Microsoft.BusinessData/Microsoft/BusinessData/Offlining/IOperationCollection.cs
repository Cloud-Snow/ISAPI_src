using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.Infrastructure.Collections;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents the interface of operation collections.</summary>
public interface IOperationCollection : Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<IOperation>, IEnumerable<IOperation>, IEnumerable
{
}
