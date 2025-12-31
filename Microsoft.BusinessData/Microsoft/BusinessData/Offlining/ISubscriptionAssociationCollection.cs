using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents an interface that defines the subscription association collection.</summary>
public interface ISubscriptionAssociationCollection : IEnumerable<ISubscriptionAssociation>, IEnumerable
{
	/// <summary>Creates the subscription association collection.</summary>
	/// <returns>The subscription association collection.</returns>
	/// <param name="name">The name of the collection.</param>
	/// <param name="methodInstance">The MethodInstance object.</param>
	/// <param name="lobSystemInstance">external system instance.</param>
	/// <param name="expireAfter">The expiration date.</param>
	/// <param name="destinationSubscription">The destination subscription object.</param>
	/// <param name="targetView">The SpecificFinder view on the destination external content type that will be populated by the association MethodInstance object.</param>
	/// <param name="properties">The key/value pair of properties.</param>
	ISubscriptionAssociation Create(string name, IMethodInstance methodInstance, ILobSystemInstance lobSystemInstance, TimeSpan expireAfter, ISubscription destinationSubscription, IView targetView, IEnumerable<KeyValuePair<string, object>> properties);
}
