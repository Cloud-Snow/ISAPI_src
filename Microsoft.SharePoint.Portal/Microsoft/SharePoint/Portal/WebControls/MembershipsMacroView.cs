using System;
using System.Data;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Xml.Serialization;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:portal:memberships")]
public class MembershipsMacroView : QuickLinksMacroView
{
	public MembershipsMacroView()
		: base(new MembershipLinkProvider())
	{
		base.ShowNewButton = false;
		base.ShowSuggestButton = false;
		base.ShowDeleteButton = false;
		base.ShowCopyToTagButton = false;
		base.ShowItemMenu = false;
	}

	protected override void OnInit(object sender, EventArgs e)
	{
		bool flag = false;
		UserProfile userProfile = GetUserProfile();
		if (userProfile != null)
		{
			flag = userProfile.IsSelf;
		}
		base.ColumnWidths = "50%;";
		base.ColumnWidths += (flag ? "10%;" : string.Empty);
		base.ColumnWidths += "20%;";
		base.ColumnWidths += "20%;";
		base.ColumnDisplayNames = StringResourceManager.GetString(LocStringId.QuickLinks_Title_Text) + "; ";
		base.ColumnDisplayNames += (flag ? (StringResourceManager.GetString(LocStringId.QuickLinks_IsPublicColumn_Text) + "; ") : string.Empty);
		base.ColumnDisplayNames = base.ColumnDisplayNames + StringResourceManager.GetString(LocStringId.QuickLinks_Group_Text) + "; ";
		base.ColumnDisplayNames = base.ColumnDisplayNames + StringResourceManager.GetString(LocStringId.Memberships_MemberCount_ColumnText) + "; ";
		base.ColumnURIs = "Title; ";
		base.ColumnURIs += (flag ? "Privacy; " : string.Empty);
		base.ColumnURIs += "Group; ";
		base.ColumnURIs += "MemberCount; ";
		base.ColumnNumberForEachItem = (flag ? 4 : 3);
		base.MaxGroupPreviewNum = -1;
		base.GroupByList = StringResourceManager.GetString(LocStringId.Memberships_Type_ColumnText) + ", ";
		base.GroupByList += "PolicyId; ";
		SupportRowSeparator = false;
		base.SupportPaging = false;
		if (!flag)
		{
			base.ShowEditButton = false;
		}
		base.OnInit(sender, e);
		base.LocIdForNoResults = LocStringId.Memberships_NoneFound_Text;
	}

	internal override string GetItemIconUrl(DataRow objectDataRow, string strContentclass, string strFileName, int iPixelSize, out string strDescription)
	{
		Guid sourceId = (Guid)objectDataRow["PolicyId"];
		return MembershipLinkProvider.GetIconUrlFromSource(sourceId, out strDescription);
	}

	protected override void GenerateHtmlForRowColumn(DataRow oneDataRow, StringBuilder strbColumnHtml, int iColumn)
	{
		if (m_rgColumnURIs[iColumn] == "PolicyId")
		{
			Guid guid = (Guid)oneDataRow[m_rgColumnURIs[iColumn]];
			if (guid == PrivacyPolicyIdConstants.MembershipsFromDistributionLists)
			{
				strbColumnHtml.Append(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.Memberships_DistributionList_Text)));
			}
			else if (guid == PrivacyPolicyIdConstants.MembershipsFromSharePointSites)
			{
				strbColumnHtml.Append(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.Memberships_TeamSite_Text)));
			}
			else
			{
				strbColumnHtml.Append(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.Memberships_Other_Text)));
			}
		}
		else
		{
			base.GenerateHtmlForRowColumn(oneDataRow, strbColumnHtml, iColumn);
		}
	}

	internal override string GenerateHtmlGroupTitle(DataRow objectDataRow, string strGroupByWhichColumnName, GroupKeyInfo gki, int iGroupIndex)
	{
		if (strGroupByWhichColumnName == "PolicyId")
		{
			Guid guid = (Guid)objectDataRow[strGroupByWhichColumnName];
			string empty = string.Empty;
			empty = ((guid == PrivacyPolicyIdConstants.MembershipsFromDistributionLists) ? StringResourceManager.GetString(LocStringId.Memberships_DistributionList_Text) : ((!(guid == PrivacyPolicyIdConstants.MembershipsFromSharePointSites)) ? StringResourceManager.GetString(LocStringId.Memberships_Other_Text) : StringResourceManager.GetString(LocStringId.Memberships_TeamSite_Text)));
			gki.strGroupKey = empty;
		}
		return base.GenerateHtmlGroupTitle(objectDataRow, strGroupByWhichColumnName, gki, iGroupIndex);
	}
}
