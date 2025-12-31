using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.Infrastructure.Collections;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents a collection of entity instance references.</summary>
public interface IEntityInstanceReferenceCollection : Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<EntityInstanceReference>, IEnumerable<EntityInstanceReference>, IEnumerable
{
}
