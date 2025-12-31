using System;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Defines methods and properties to handle subscription associations. </summary>
public interface ISubscriptionAssociation : IMetadataObject, IMetadataStruct
{
	/// <summary>Gets or sets whether the subscription association is enabled.</summary>
	/// <returns>true if enabled; otherwise, false.</returns>
	bool Enabled { get; set; }

	/// <summary>Indicates how often to refresh the cache subscription association.</summary>
	/// <returns>The time span after which to refresh the cache.</returns>
	TimeSpan ExpireAfter { get; set; }

	/// <summary>Gets or sets the method instance definition for the association.</summary>
	/// <returns>The method instance definition.</returns>
	IMethodInstance MethodInstance { get; set; }

	/// <summary>Gets or sets an external system instance.</summary>
	/// <returns>An external system instance.</returns>
	ILobSystemInstance LobSystemInstance { get; set; }

	/// <summary>Retrieves a collection of values that must be passed as input parameters to the query.</summary>
	/// <returns>The collection of values to pass as input parameters.</returns>
	IFilterCollection Filters { get; }

	/// <summary>Gets a back-pointer to the subscription object that contains this association.</summary>
	/// <returns>A back-pointer to the subscription object.</returns>
	ISubscription SourceSubscription { get; }

	/// <summary>Gets or sets a pointer to the subscription for the view returned by this association.</summary>
	/// <returns>A pointer to the subscription.</returns>
	ISubscription DestinationSubscription { get; set; }

	/// <summary>Gets the target view that the cache subscription applies to.</summary>
	/// <returns>The target view that the cache subscription applies to.</returns>
	IView TargetView { get; }

	/// <summary>Deletes the SubscriptionAssociation object from the association collection of the subscription cache.</summary>
	void Delete();

	/// <summary>Updates the cache SubscriptionAssociation definition.</summary>
	void Update();
}
