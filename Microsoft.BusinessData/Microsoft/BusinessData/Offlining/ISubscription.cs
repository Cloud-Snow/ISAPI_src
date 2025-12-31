using System;
using System.Collections.Generic;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents a client-only interface, which defines methods and properties that handle subscriptions.</summary>
public interface ISubscription : IMetadataObject, IMetadataStruct
{
	/// <summary>Gets or sets whether the subscription is enabled.</summary>
	/// <returns>true if enabled; otherwise, false.</returns>
	bool Enabled { get; set; }

	/// <summary>Indicates how often to refresh the cache subscription.</summary>
	/// <returns>The time span after which a refresh is due.</returns>
	TimeSpan ExpireAfter { get; set; }

	/// <summary>Gets the time when the last refresh of the subscription is completed.</summary>
	/// <returns>The time when the last refresh of the subscription is completed.</returns>
	DateTime LastRefreshed { get; }

	/// <summary>Gets the refresh status of the cache subscription.</summary>
	/// <returns>The refresh status of the cache subscription.</returns>
	RefreshStatus RefreshStatus { get; }

	/// <summary>Gets the LobSystem instance of the subscription.</summary>
	/// <returns>The LobSystem instance of the subscription.</returns>
	ILobSystemInstance LobSystemInstance { get; }

	/// <summary>Returns the collection of query definitions that are used to populate the subscription.</summary>
	/// <returns>The collection of query definitions.</returns>
	ISubscriptionQueryCollection Queries { get; }

	/// <summary>Gets the collection of association definitions used to populate the subscription.</summary>
	/// <returns>The collection of association definitions.</returns>
	ISubscriptionAssociationCollection Associations { get; }

	/// <summary>Gets the collection of subscription identities.</summary>
	/// <returns>The collection of subscription identities.</returns>
	IList<Identity> Identities { get; }

	/// <summary>Gets the view for which the cache subscription applies.</summary>
	/// <returns>The view for which the cache subscription applies.</returns>
	IView View { get; }

	/// <summary>Gets the external content type version.</summary>
	/// <returns>The external content type version.</returns>
	Version EntityVersion { get; }

	/// <summary>Updates the cache subscription definition information.</summary>
	void Update();

	/// <summary>Triggers the refresh process for the cache subscription.</summary>
	void RequestRefresh();

	/// <summary>Triggers the refresh process for the cache subscription with a high priority.</summary>
	/// <param name="priority">A Boolean value to set the refresh as high priority.</param>
	void RequestRefresh(bool priority);

	/// <summary>Cancels a high priority request for refreshing the subscription.</summary>
	void CancelHighPriorityRefresh();

	/// <summary>Returns the status of the subscription.</summary>
	/// <returns>The status of the subscription.</returns>
	ISubscriptionRefreshStatus GetStatus();

	/// <summary>Returns the progress information about queries of the subscription.</summary>
	/// <returns>The progress information about queries.</returns>
	IProgressSummary GetQueryProgressSummary();

	/// <summary>Returns the progress information about instances to refresh for the subscription.</summary>
	/// <returns>The progress information about instances to refresh.</returns>
	IProgressSummary GetMemberProgressSummary();

	/// <summary>Returns the progress information about associations to navigate for the subscription.</summary>
	/// <returns>The progress information about associations.</returns>
	IProgressSummary GetAssociationProgressSummary();

	/// <summary>Returns the members of the subscription.</summary>
	/// <returns>The members of the subscription.</returns>
	IEnumerator<IEntityInstance> GetMembers();

	/// <summary>Returns the members of the subscription that were added or modified since the previous call, as identified by the token. </summary>
	/// <returns>A list of member external items.</returns>
	/// <param name="token">The members token.</param>
	IEnumerator<ICacheChangeInfo> GetChangedMembers(long token);

	/// <summary>Returns the member count of this subscription.</summary>
	/// <returns>The member count.</returns>
	int GetMemberCount();

	/// <summary>Adds an existing offline external item to the list of subscription members of the subscription.</summary>
	/// <param name="id">The identity identifier.</param>
	void AddTemporaryMember(Identity id);

	IEntityInstanceEnumerator FindMembersFiltered(IFilterCollection filterCollection, string finderName, bool allowPartialData);
}
