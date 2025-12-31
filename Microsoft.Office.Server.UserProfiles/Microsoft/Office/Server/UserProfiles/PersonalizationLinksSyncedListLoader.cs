using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a synchronized list of personalization sites.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PersonalizationLinksSyncedListLoader : SyncedListLoader
{
	private ArrayList m_SortedList;

	public override ArrayList Items
	{
		get
		{
			if (m_SortedList == null)
			{
				m_SortedList = base.Items;
				m_SortedList.Sort(new Microsoft.Office.Server.UserProfiles.ServerLinkSorter());
			}
			return m_SortedList;
		}
	}

	/// <param name="serverContext"></param>
	[Obsolete("Use PersonalizationLinksSyncedListLoader.Get(SPServiceContext) instead")]
	public PersonalizationLinksSyncedListLoader(ServerContext serverContext)
		: base(serverContext?.ServiceContext, Microsoft.Office.Server.Administration.UserProfileApplication.PersonalizationLinksListId)
	{
	}

	public PersonalizationLinksSyncedListLoader(SPServiceContext serviceContext)
		: base(serviceContext, Microsoft.Office.Server.Administration.UserProfileApplication.PersonalizationLinksListId)
	{
	}

	[Obsolete("Use PersonalizationLinksSyncedListLoader.Get() instead")]
	public PersonalizationLinksSyncedListLoader()
		: this(SPServiceContext.Current)
	{
	}

	private PersonalizationLinksSyncedListLoader(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
		: base(userProfileApplicationProxy, partitionID, Microsoft.Office.Server.Administration.UserProfileApplication.PersonalizationLinksListId)
	{
	}

	public static PersonalizationLinksSyncedListLoader Get()
	{
		return Get(SPServiceContext.Current);
	}

	public static PersonalizationLinksSyncedListLoader Get(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return Get(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext), partitionID);
	}

	internal static PersonalizationLinksSyncedListLoader Get(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		return userProfileApplicationProxy.GetPersonalizationLinksSyncedListLoader(partitionID);
	}

	internal static PersonalizationLinksSyncedListLoader GetInstanceForProxy(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		return new PersonalizationLinksSyncedListLoader(userProfileApplicationProxy, partitionID);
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
