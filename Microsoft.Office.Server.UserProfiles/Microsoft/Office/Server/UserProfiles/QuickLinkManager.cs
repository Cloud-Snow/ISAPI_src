using System;
using System.Collections.Specialized;
using System.Data;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the entry point for managing <see cref="T:Microsoft.Office.Server.UserProfiles.QuickLink" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class QuickLinkManager : PrivacyItemManagerBase<QuickLink>
{
	public override PrivacyPolicyItem DefaultPolicy => (PrivacyPolicyItem)PrivacyPolicyManager.GetInstance(m_objOwnerProfile.ProfileManager)[PrivacyPolicyIdConstants.MyLinksOnMySite];

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.QuickLinkManager" /> class.</summary>
	/// <param name="userProfile">
	///   <see cref="F:Microsoft.Office.Server.UserProfiles.ObjectTypes.UserProfile" /> object associated with this <see cref="T:Microsoft.Office.Server.UserProfiles.QuickLinkManager" /> object.</param>
	public QuickLinkManager(UserProfile userProfile)
		: base(userProfile, Microsoft.Office.Server.UserProfiles.InternalQueryType.QuickLinks)
	{
	}

	internal override QuickLink[] GetItemsFromPrivacyItemLoader(Microsoft.Office.Server.UserProfiles.PrivacyItemLoader privacyItemLoader, Privacy privacyLevel)
	{
		return privacyItemLoader.GetLinks(privacyLevel).ToArray();
	}

	/// <summary>Gets a list of groups.</summary>
	/// <returns>System.Collections.Specialized.StringCollection. Collection that represents a list of groups.</returns>
	public override StringCollection GetGroupList()
	{
		StringCollection groupList = base.GetGroupList();
		groupList.Add(Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_BestBetGroup);
		groupList.Add(Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_DocLibsGroup);
		groupList.Add(Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_AssetLibsGroup);
		groupList.Add(Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_ProcRepsGroup);
		AppendUniqueGroupList(groupList);
		return groupList;
	}

	/// <param name="dataTable">..</param>
	protected internal override void ModifyDataTable(DataTable dataTable)
	{
		dataTable.Columns.Add("ContentClass", typeof(string));
		dataTable.Columns.Add("Type", typeof(string));
	}

	/// <param name="dataRow">..</param>
	/// <param name="privacyItem">..</param>
	protected internal override void ModifyDataRow(DataRow dataRow, QuickLink privacyItem)
	{
		dataRow["ContentClass"] = privacyItem.ContentClass;
		switch (privacyItem.ContentClass)
		{
		case "urn:content-classes:SPSCategory":
			dataRow["Type"] = StringResourceManager.GetString("QuickLinks_Type_Category_Text");
			return;
		case "Document":
			dataRow["Type"] = StringResourceManager.GetString("QuickLinks_Type_Document_Text");
			return;
		}
		if (dataRow["ContentClass"].ToString().StartsWith("STS_List", StringComparison.OrdinalIgnoreCase))
		{
			dataRow["Type"] = StringResourceManager.GetString("QuickLinks_Type_List_Text");
		}
		else
		{
			dataRow["Type"] = StringResourceManager.GetString("QuickLinks_Type_WebPage_Text");
		}
	}

	/// <returns>Microsoft.SharePoint.Portal.UserProfiles.QuickLink. The <see cref="T:Microsoft.Office.Server.UserProfiles.QuickLink" /> object that represents a quick link.</returns>
	/// <param name="strTitle">The title of the quick link.</param>
	/// <param name="strUrl">The URL of the quick link.</param>
	/// <param name="groupType">….</param>
	/// <param name="strGroup">The name of group for the quick link.</param>
	/// <param name="privacyLevel">….</param>
	public QuickLink Create(string strTitle, string strUrl, QuickLinkGroupType groupType, string strGroup, Privacy privacyLevel)
	{
		return new QuickLink(m_objOwnerProfile, strTitle, strUrl, groupType, strGroup, privacyLevel);
	}
}
