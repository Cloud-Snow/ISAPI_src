using System.Collections;
using System.Collections.Generic;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents an interface that defines the subscription collection.</summary>
public interface ISubscriptionCollection : IEnumerable<ISubscription>, IEnumerable
{
}
