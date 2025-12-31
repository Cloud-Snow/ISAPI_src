using System;
using System.Data;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Xml.Serialization;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:portal:membershipswizard")]
public class MembershipsWizardMicroView : PrivacyItemWizardMicroView
{
	public MembershipsWizardMicroView()
		: base(new MembershipLinkProvider())
	{
		base.ResultListID = "SPS_MEMWIZ";
	}

	protected override void OnInit(object sender, EventArgs e)
	{
		base.ColumnWidths = "40%;";
		base.ColumnWidths += "20%;";
		base.ColumnWidths += "20%;";
		base.ColumnWidths += "20%;";
		base.ColumnDisplayNames = StringResourceManager.GetString(LocStringId.QuickLinks_PersonTitle_Text) + "; ";
		base.ColumnDisplayNames = base.ColumnDisplayNames + StringResourceManager.GetString(LocStringId.QuickLinks_IsPublicColumn_Text) + "; ";
		base.ColumnDisplayNames = base.ColumnDisplayNames + StringResourceManager.GetString(LocStringId.Memberships_Type_Text) + "; ";
		base.ColumnDisplayNames = base.ColumnDisplayNames + string.Empty + "; ";
		base.ColumnURIs = "Title; ";
		base.ColumnURIs += "Privacy; ";
		base.ColumnURIs += "PolicyId; ";
		base.ColumnURIs += "Edit; ";
		base.LocIdForNoResults = LocStringId.Memberships_NoneFound_Text;
		base.ColumnNumberForEachItem = 4;
		base.OnInit(sender, e);
	}

	protected override void GenerateHtmlForRowColumn(DataRow oneDataRow, StringBuilder strbColumnHtml, int iColumn)
	{
		switch (iColumn)
		{
		case 1:
			GenerateHtmlForPrivacyEdit(oneDataRow, strbColumnHtml);
			break;
		case 2:
		{
			Guid guid = (Guid)oneDataRow["PolicyId"];
			if (guid == PrivacyPolicyIdConstants.MembershipsFromDistributionLists)
			{
				strbColumnHtml.Append(StringResourceManager.GetString(LocStringId.Memberships_DistributionList_Text));
			}
			else if (guid == PrivacyPolicyIdConstants.MembershipsFromSharePointSites)
			{
				strbColumnHtml.Append(StringResourceManager.GetString(LocStringId.Memberships_TeamSite_Text));
			}
			else
			{
				strbColumnHtml.Append(StringResourceManager.GetString(LocStringId.Memberships_Other_Text));
			}
			break;
		}
		case 3:
			GenerateHtmlForEditButton(oneDataRow, strbColumnHtml, "Membership");
			break;
		default:
			base.GenerateHtmlForRowColumn(oneDataRow, strbColumnHtml, iColumn);
			break;
		}
	}
}
