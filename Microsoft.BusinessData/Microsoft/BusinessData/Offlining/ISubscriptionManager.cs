using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents an interface that contains all public subscription management methods.</summary>
public interface ISubscriptionManager
{
	/// <summary>Gets a single cache subscription given its ID.</summary>
	/// <returns>Returns <see cref="T:Microsoft.BusinessData.Offlining.ISubscription" />.The subscription.</returns>
	/// <param name="id">The given ID of the subscription.</param>
	ISubscription GetSubscription(int id);

	/// <summary>gets a single cache subscription given the view and the subscription name.</summary>
	/// <returns>Returns <see cref="T:Microsoft.BusinessData.Offlining.ISubscription" />.The subscription.</returns>
	/// <param name="view">The view of the subscription.</param>
	/// <param name="subscriptionName">The subscription programmatic name.</param>
	ISubscription GetSubscription(IView view, string subscriptionName);

	/// <summary>Gets a single cache subscription given the fully qualified name of the view and the subscription name.</summary>
	/// <returns>Returns <see cref="T:Microsoft.BusinessData.Offlining.ISubscription" />.The subscription.</returns>
	/// <param name="entityNamespace">The namespace of the subscription Entity.</param>
	/// <param name="entityName">The name of the subscription Entity.</param>
	/// <param name="viewName">The namespace of the subscription View.</param>
	/// <param name="subscriptionName">The subscription programmatic name.</param>
	ISubscription GetSubscription(string entityNamespace, string entityName, string viewName, string subscriptionName);

	/// <summary>Gets all subscriptions in the cache.</summary>
	/// <returns>Returns <see cref="T:Microsoft.BusinessData.Offlining.ISubscriptionCollection" />.All subscriptions in the cache.</returns>
	ISubscriptionCollection GetSubscriptions();

	/// <summary>Gets all subscriptions in the cache associated with the given solution.</summary>
	/// <returns>Returns <see cref="T:Microsoft.BusinessData.Offlining.ISubscriptionCollection" />.All subscriptions in the cache associated with the given solution.</returns>
	/// <param name="solutionId">ID of the solution.</param>
	ISubscriptionCollection GetSubscriptions(string solutionId);
}
