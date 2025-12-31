using System;
using System.Data;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class HybridPersonalSiteLinksList : Microsoft.Office.Server.UserProfiles.ProfileLinkList
{
	internal HybridPersonalSiteLinksList(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
		: base(userProfileApplicationProxy, partitionID, Microsoft.Office.Server.Administration.UserProfileApplication.HybridPersonalSiteLinksListId)
	{
	}

	internal void SetLoneListDataRow(string url, string targetTo)
	{
		string empty = string.Empty;
		string empty2 = string.Empty;
		bool flag = false;
		if (GetListData().Rows.Count == 1)
		{
			DataRow dataRow = m_Data.Rows[0];
			empty = (string)dataRow["Url"];
			empty2 = (string)dataRow["TargetTo"];
			if (!string.Equals(empty, url, StringComparison.OrdinalIgnoreCase) || !string.Equals(empty2, targetTo, StringComparison.OrdinalIgnoreCase))
			{
				flag = true;
			}
		}
		else
		{
			flag = true;
		}
		if (flag)
		{
			while (m_Data.Rows.Count > 0)
			{
				DeleteListData(new long[1] { (long)m_Data.Rows[0]["ItemId"] });
			}
			AddListData(url, string.Empty, string.Empty, string.Empty, string.Empty, targetTo, 0L);
		}
	}

	internal override void AddListData(string url, string title, string description, string imageUrl, string owner, string targetTo, long type)
	{
		if (!m_hasFetchedItems)
		{
			LoadListItems();
		}
		if (m_Data.Rows.Count > 0)
		{
			throw new NotSupportedException("Only one hybrid personal site is supported");
		}
		base.AddListData(url, title, description, imageUrl, owner, targetTo, type);
	}
}
