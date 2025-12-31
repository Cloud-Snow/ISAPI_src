using System;
using System.Collections;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.UserProfiles;

public abstract class SyncedAudienceListLoader : SyncedListLoader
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

	internal SyncedAudienceListLoader(SPServiceContext sPServiceContext, Guid listId)
		: base(sPServiceContext, listId)
	{
	}

	internal SyncedAudienceListLoader(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, Guid listId)
		: base(userProfileApplicationProxy, partitionID, listId)
	{
	}

	internal string GetUrlForUser(UserProfile user)
	{
		if (user == null)
		{
			throw new ArgumentNullException("user");
		}
		return GetUrlForUser(user.IsSelf, (string)user["AccountName"].Value);
	}

	internal string GetUrlForUser(bool userIsSelf, string accountName)
	{
		if (accountName == null)
		{
			throw new ArgumentNullException("accountName");
		}
		if (Items.Count > 0)
		{
			if (userIsSelf)
			{
				ArrayList targetedItems = GetTargetedItems();
				if (targetedItems.Count > 0)
				{
					ServerLink serverLink = (ServerLink)targetedItems[0];
					return serverLink.Url;
				}
			}
			else
			{
				Hashtable newAudienceHash = null;
				Hashtable newDlHash = null;
				Hashtable newSharePointGroupHash = null;
				AudienceManager audienceManager = new AudienceManager(base.UserProfileApplicationProxy, base.PartitionID);
				ArrayList userAudienceIDs = audienceManager.GetUserAudienceIDs(accountName, needAudienceName: false, null);
				if (userAudienceIDs != null)
				{
					AudienceLoader.ConvertUserAudienceIdListToDictionary(userAudienceIDs, ref newAudienceHash, ref newDlHash, ref newSharePointGroupHash);
					foreach (ServerLink item in Items)
					{
						string[] globalAudienceIDs = null;
						string[] dlDistinguishedNames = null;
						string[] sharePointGroupNames = null;
						int audienceIDsFromText = AudienceManager.GetAudienceIDsFromText(item.TargetTo, out globalAudienceIDs, out dlDistinguishedNames, out sharePointGroupNames);
						if (audienceIDsFromText <= 0)
						{
							continue;
						}
						string[] array = globalAudienceIDs;
						foreach (string text in array)
						{
							if (!string.IsNullOrEmpty(text) && newAudienceHash.ContainsKey(text))
							{
								return item.Url;
							}
						}
						string[] array2 = dlDistinguishedNames;
						foreach (string text2 in array2)
						{
							if (!string.IsNullOrEmpty(text2) && newDlHash.ContainsKey(text2))
							{
								return item.Url;
							}
						}
						string[] array3 = sharePointGroupNames;
						foreach (string text3 in array3)
						{
							if (!string.IsNullOrEmpty(text3) && newSharePointGroupHash.ContainsKey(text3))
							{
								return item.Url;
							}
						}
					}
				}
			}
		}
		return null;
	}

	protected override object GetOneListItem(long itemId, string strTitle, string uri, long exInt1, string strTargetTo)
	{
		ServerLink serverLink = new ServerLink();
		serverLink.Title = strTitle;
		serverLink.Url = uri;
		serverLink.LinkType = 72057594037927936L;
		serverLink.IsMember = false;
		serverLink.IsPublished = false;
		serverLink.TargetTo = strTargetTo;
		return serverLink;
	}
}
