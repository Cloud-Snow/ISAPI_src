using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents an interface that defines the collection of subscription queries.</summary>
public interface ISubscriptionQueryCollection : IEnumerable<ISubscriptionQuery>, IEnumerable
{
	/// <summary>Creates the collection of subscription queries.</summary>
	/// <returns>The collection of subscription queries.</returns>
	/// <param name="name">The name of the subscription query.</param>
	/// <param name="methodInstance">The methodInstance object.</param>
	/// <param name="expireAfter">Specifies how often to refresh the subscription query.</param>
	/// <param name="properties">The key/value property collection.</param>
	ISubscriptionQuery Create(string name, IMethodInstance methodInstance, TimeSpan expireAfter, IEnumerable<KeyValuePair<string, object>> properties);
}
