using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Security.Permissions;
using System.Web.UI;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class MembershipLinkProvider : LinkProvider
{
	private MembershipManager m_objItemManager;

	private UserProfile m_objProfile;

	public override bool ShowNewLink => false;

	public override int Count
	{
		get
		{
			if (!m_Count.HasValue)
			{
				m_Count = m_objItemManager.GetItems().Length;
			}
			return m_Count.Value;
		}
	}

	public MembershipLinkProvider()
	{
		DeleteOneLocId = LocStringId.QuickLinks_ConfirmDelete_Text;
		DeleteMultipleLocId = LocStringId.QuickLinks_ConfirmMultipleDelete_Text;
		LinkMode = "Membership";
		CreateNewLocId = LocStringId.QuickLinks_NewLink_Text;
		EditLocId = LocStringId.QuickLinks_EditMemberships_Text;
		EditTooltipLocId = LocStringId.QuickLinks_EditMembershipsTooltip_Text;
		AdminPageLocId = LocStringId.MyPage_ManageMemberships_Text;
		ExpandGroupLocId = LocStringId.QuickLinks_Memberships_GroupExpandLink_Label;
		CollapseGroupLocId = LocStringId.QuickLinks_Memberships_GroupCollapseLink_Label;
	}

	public override PrivacyItem[] GetItems(Page page)
	{
		if (base.EnableSampleData && SPContext.Current.IsDesignTime)
		{
			return LinkProvider.GetSampleData();
		}
		Privacy effectivePrivacy = MySitePublicWebPartPage.GetEffectivePrivacy(page);
		List<PrivacyItem> list = new List<PrivacyItem>();
		ProfilePropertyLoader profilePropertyLoader = null;
		if (page is IPersonalPage personalPage)
		{
			profilePropertyLoader = personalPage.ProfilePropertyLoader;
		}
		Membership[] items = m_objItemManager.GetItems(effectivePrivacy);
		foreach (PrivacyItem privacyItem in items)
		{
			MemberGroup membershipGroup = ((Membership)privacyItem).MembershipGroup;
			if (profilePropertyLoader == null || !profilePropertyLoader.DisplayMemberships.ContainsKey(membershipGroup.Id))
			{
				list.Add(privacyItem);
			}
		}
		return list.ToArray();
	}

	public override void OnInit(UserProfile userProfile)
	{
		if (m_objItemManager == null)
		{
			m_objProfile = userProfile;
			if (userProfile != null)
			{
				m_objItemManager = userProfile.Memberships;
			}
			IsFeatureDisabled = GetPrivacyPolicy(PrivacyPolicyIdConstants.MembershipsFromSharePointSites).PrivacyPolicy == PrivacyPolicy.Disabled && GetPrivacyPolicy(PrivacyPolicyIdConstants.MembershipsFromDistributionLists).PrivacyPolicy == PrivacyPolicy.Disabled;
		}
	}

	public override void Delete(int linkId)
	{
		m_objItemManager[linkId].Delete();
	}

	public override IEnumerable GetEnumerable()
	{
		return m_objItemManager.GetItems();
	}

	public override DataSet GetDataSet(Page page)
	{
		return GetDataSet(page, MembershipSortType.Size);
	}

	public DataSet GetDataSet(Page page, MembershipSortType sortBy)
	{
		DataSet dataSet = m_objItemManager.GetDataSet(MySitePublicWebPartPage.GetEffectivePrivacy(page), sortBy);
		if (IsPublicView(page) && page is IPersonalPage personalPage)
		{
			List<DataRow> list = new List<DataRow>();
			Hashtable displayMemberships = personalPage.ProfilePropertyLoader.DisplayMemberships;
			foreach (DataRow row in dataSet.Tables[0].Rows)
			{
				long num = (long)row["LinkMemberGroupId"];
				if (displayMemberships.ContainsKey(num))
				{
					list.Add(row);
				}
			}
			foreach (DataRow item in list)
			{
				item.Delete();
			}
			dataSet.AcceptChanges();
		}
		bool flag = GetPrivacyPolicy(PrivacyPolicyIdConstants.MembershipsFromSharePointSites).PrivacyPolicy == PrivacyPolicy.Disabled;
		bool flag2 = GetPrivacyPolicy(PrivacyPolicyIdConstants.MembershipsFromDistributionLists).PrivacyPolicy == PrivacyPolicy.Disabled;
		if (flag || flag2)
		{
			List<DataRow> list2 = new List<DataRow>();
			foreach (DataRow row2 in dataSet.Tables[0].Rows)
			{
				Guid guid = (Guid)row2["PolicyId"];
				if ((flag && guid.Equals(PrivacyPolicyIdConstants.MembershipsFromSharePointSites)) || (flag2 && guid.Equals(PrivacyPolicyIdConstants.MembershipsFromDistributionLists)))
				{
					list2.Add(row2);
				}
			}
			foreach (DataRow item2 in list2)
			{
				item2.Delete();
			}
			dataSet.AcceptChanges();
		}
		return dataSet;
	}

	public override string GetDetailLink()
	{
		if (m_objProfile != null && m_objProfile.IsSelf)
		{
			return UserProfileGlobal.GetMySitePortalLayoutsUrl(m_objProfile, "MyMemberships.aspx");
		}
		return null;
	}

	internal static string GetIconUrlFromSource(Guid sourceId, out string strDescription)
	{
		string empty = string.Empty;
		if (sourceId == PrivacyPolicyIdConstants.MembershipsFromDistributionLists)
		{
			empty = "memberships_16.png";
			strDescription = StringResourceManager.GetString(LocStringId.Memberships_DistributionLists_Text);
		}
		else if (sourceId == PrivacyPolicyIdConstants.MembershipsFromSharePointSites)
		{
			empty = "SharePointFoundation16.png";
			strDescription = StringResourceManager.GetString(LocStringId.Memberships_TeamSites_Text);
		}
		else
		{
			empty = "memberother.gif";
			strDescription = StringResourceManager.GetString(LocStringId.Memberships_Other_Text);
		}
		return ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, empty);
	}
}
