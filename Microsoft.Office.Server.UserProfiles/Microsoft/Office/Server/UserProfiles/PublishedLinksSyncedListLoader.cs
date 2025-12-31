using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a synchronized list of personalization sites.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PublishedLinksSyncedListLoader : SyncedListLoader
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PublishedLinksSyncedListLoader" /> class.</summary>
	/// <param name="serverContext">The server context that contains the source or destination contextual information.</param>
	[Obsolete("ServerContext parameter is obsolete, use PublishedLinksSyncedListLoader.Get(SPServiceContext) instead.")]
	public PublishedLinksSyncedListLoader(ServerContext serverContext)
		: base(serverContext?.ServiceContext, Microsoft.Office.Server.Administration.UserProfileApplication.PublishedLinksListId)
	{
	}

	public PublishedLinksSyncedListLoader(SPServiceContext serviceContext)
		: base(serviceContext, Microsoft.Office.Server.Administration.UserProfileApplication.PublishedLinksListId)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PublishedLinksSyncedListLoader" /> class.</summary>
	[Obsolete("Use PublishedLinksSyncedListLoader.Get() instead")]
	public PublishedLinksSyncedListLoader()
		: this(SPServiceContext.Current)
	{
	}

	private PublishedLinksSyncedListLoader(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
		: base(userProfileApplicationProxy, partitionID, Microsoft.Office.Server.Administration.UserProfileApplication.PublishedLinksListId)
	{
	}

	public static PublishedLinksSyncedListLoader Get()
	{
		return Get(SPServiceContext.Current);
	}

	public static PublishedLinksSyncedListLoader Get(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return Get(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext), partitionID);
	}

	internal static PublishedLinksSyncedListLoader Get(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		return userProfileApplicationProxy.GetPublishedLinksSyncedListLoader(partitionID);
	}

	internal static PublishedLinksSyncedListLoader GetInstanceForProxy(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		return new PublishedLinksSyncedListLoader(userProfileApplicationProxy, partitionID);
	}

	/// <param name="itemId"></param>
	/// <param name="strTitle"></param>
	/// <param name="uri"></param>
	/// <param name="exInt1"></param>
	/// <param name="strTargetTo"></param>
	protected override object GetOneListItem(long itemId, string strTitle, string uri, long exInt1, string strTargetTo)
	{
		ServerLink serverLink = new ServerLink();
		serverLink.Title = strTitle;
		serverLink.Url = uri;
		serverLink.LinkType = exInt1;
		serverLink.IsMember = false;
		serverLink.IsPublished = true;
		serverLink.TargetTo = strTargetTo;
		return serverLink;
	}
}
