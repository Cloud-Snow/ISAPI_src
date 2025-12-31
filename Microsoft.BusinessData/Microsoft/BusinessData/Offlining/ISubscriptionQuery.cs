using System;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Defines methods and properties that handle the subscription query.</summary>
public interface ISubscriptionQuery : IMetadataObject, IMetadataStruct
{
	/// <summary>Gets and sets whether the subscription query is enabled.</summary>
	/// <returns>true if enabled; otherwise, false.</returns>
	bool Enabled { get; set; }

	/// <summary>Gets the DateTime at which the query was last executed. </summary>
	/// <returns>The DateTime at which the query was last executed.</returns>
	DateTime LastRefreshed { get; }

	/// <summary>Gets the refresh status of the query.</summary>
	/// <returns>The refresh status of the query.</returns>
	RefreshStatus RefreshStatus { get; }

	/// <summary>Indicates how often to refresh the cache subscription query.</summary>
	/// <returns>The expiration time span.</returns>
	TimeSpan ExpireAfter { get; set; }

	/// <summary>Gets or sets the method instance definition for the query. </summary>
	/// <returns>The method instance definition for the query.</returns>
	IMethodInstance MethodInstance { get; set; }

	/// <summary>Gets the exception information of the last refresh attempt.</summary>
	/// <returns>The exception information of the last refresh attempt.</returns>
	Exception LastException { get; }

	/// <summary>Gets a collection of values that must be passed as input parameters to the query.</summary>
	/// <returns>A collection of query parameters.</returns>
	IFilterCollection Filters { get; }

	/// <summary>Gets the subscription object that contains this query.</summary>
	/// <returns>The subscription object that contains this query.</returns>
	ISubscription Subscription { get; }

	/// <summary>Deletes the SubscriptionQuery object from the Queries collection on the cache subscription object.</summary>
	void Delete();

	/// <summary>Updates the cache SubscriptionQuery definition information in the external data store.</summary>
	void Update();
}
