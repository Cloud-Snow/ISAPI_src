using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the synchronized list of global personal site locations.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class GlobalPersonalSitesListSyncedListLoader : SyncedAudienceListLoader
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.GlobalPersonalSitesListSyncedListLoader" /> class.</summary>
	/// <param name="serverContext">The server context that contains the source or destination contextual information.</param>
	[Obsolete("Use GlobalPersonalSitesListSyncedListLoader.Get(SPServiceContext) instead")]
	public GlobalPersonalSitesListSyncedListLoader(ServerContext serverContext)
		: base(serverContext?.ServiceContext, Microsoft.Office.Server.Administration.UserProfileApplication.PersonalSiteLinksListId)
	{
	}

	public GlobalPersonalSitesListSyncedListLoader(SPServiceContext serviceContext)
		: base(serviceContext, Microsoft.Office.Server.Administration.UserProfileApplication.PersonalSiteLinksListId)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.GlobalPersonalSitesListSyncedListLoader" /> class.</summary>
	[Obsolete("Use GlobalPersonalSitesListSyncedListLoader.Get() instead")]
	public GlobalPersonalSitesListSyncedListLoader()
		: this(SPServiceContext.Current)
	{
	}

	private GlobalPersonalSitesListSyncedListLoader(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
		: base(userProfileApplicationProxy, partitionID, Microsoft.Office.Server.Administration.UserProfileApplication.PersonalSiteLinksListId)
	{
	}

	public static GlobalPersonalSitesListSyncedListLoader Get()
	{
		return Get(SPServiceContext.Current);
	}

	public static GlobalPersonalSitesListSyncedListLoader Get(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return Get(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext), partitionID);
	}

	internal static GlobalPersonalSitesListSyncedListLoader Get(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		return userProfileApplicationProxy.GetGlobalPersonalSitesListSyncedListLoader(partitionID);
	}

	internal static GlobalPersonalSitesListSyncedListLoader GetInstanceForProxy(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		return new GlobalPersonalSitesListSyncedListLoader(userProfileApplicationProxy, partitionID);
	}

	internal string GetGlobalPersonalSiteUrlForUser(UserProfile user)
	{
		return GetUrlForUser(user);
	}

	internal string GetGlobalPersonalSiteUrlForUser(bool userIsSelf, string accountName)
	{
		return GetUrlForUser(userIsSelf, accountName);
	}
}
