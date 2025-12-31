using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class GlobalHybridPersonalSiteSyncedListLoader : SyncedAudienceListLoader
{
	private GlobalHybridPersonalSiteSyncedListLoader(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
		: base(userProfileApplicationProxy, partitionID, Microsoft.Office.Server.Administration.UserProfileApplication.HybridPersonalSiteLinksListId)
	{
	}

	internal static Microsoft.Office.Server.UserProfiles.GlobalHybridPersonalSiteSyncedListLoader Get()
	{
		return Get(SPServiceContext.Current);
	}

	internal static Microsoft.Office.Server.UserProfiles.GlobalHybridPersonalSiteSyncedListLoader Get(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return Get(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext), partitionID);
	}

	internal static Microsoft.Office.Server.UserProfiles.GlobalHybridPersonalSiteSyncedListLoader Get(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		return userProfileApplicationProxy.GetGlobalHybridPersonalSiteSyncedListLoader(partitionID);
	}

	internal static Microsoft.Office.Server.UserProfiles.GlobalHybridPersonalSiteSyncedListLoader GetInstanceForProxy(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		return new Microsoft.Office.Server.UserProfiles.GlobalHybridPersonalSiteSyncedListLoader(userProfileApplicationProxy, partitionID);
	}

	internal string GetGlobalHybridPersonalSiteUrlForUser(UserProfile user)
	{
		if (IsEveryPersonalSiteHybrid())
		{
			return HybridPersonalSiteUrl().ToString();
		}
		return GetUrlForUser(user);
	}

	internal string GetGlobalHybridPersonalSiteUrlForUser(bool userIsSelf, string accountName)
	{
		if (IsEveryPersonalSiteHybrid())
		{
			return HybridPersonalSiteUrl().ToString();
		}
		return GetUrlForUser(userIsSelf, accountName);
	}

	internal bool IsEveryPersonalSiteHybrid()
	{
		if (Items != null && Items.Count > 0)
		{
			return string.IsNullOrEmpty(((ServerLink)Items[0]).TargetTo);
		}
		return false;
	}

	internal Uri HybridPersonalSiteUrl()
	{
		if (Items == null || Items.Count == 0)
		{
			return null;
		}
		return new Uri(((ServerLink)Items[0]).Url);
	}
}
