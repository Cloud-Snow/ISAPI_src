using System;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Xml.Serialization;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:portal:quicklinks")]
public abstract class PrivacyItemMicroView : PrivacyItemView
{
	public PrivacyItemMicroView(LinkProvider linkProvider)
		: base(linkProvider)
	{
	}

	protected override void OnInit(object sender, EventArgs e)
	{
		base.ColumnWidths = "100%;";
		base.SupportSortBy = false;
		base.SupportActionsMenu = false;
		base.ColumnURIs = "Title";
		base.ColumnNumberForEachItem = 1;
		base.GroupByList = StringResourceManager.GetString(LocStringId.QuickLinks_Group_Text) + " , Group";
		base.MaxMatchingItemsNumber = 0;
		base.MaxGroupPreviewNum = 10;
		base.EnableSmartGrouping = false;
		base.IncludeManagementControls = false;
		base.RenderRowSeparatorAfterTheGroupTitle = false;
		SupportRowSeparator = false;
		base.UseDefaultStyles = false;
		base.SupportPaging = false;
		base.FixLayout = true;
		base.SpacingStyleSheetID = 41;
		base.OnInit(sender, e);
	}

	internal override string GenerateHtmlResultFooter()
	{
		if (Page is IPersonalPage personalPage && personalPage.Profile.IsSelf)
		{
			SPServiceContext current = SPServiceContext.Current;
			UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(current);
			string mySitePortalUrl = proxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, current);
			bool flag = m_nTotalMatches != 0;
			bool flag2 = mySitePortalUrl != null && m_LinkProvider.ShowNewLink;
			StringBuilder stringBuilder = AcquireStringBuilder(512);
			if (flag || flag2)
			{
				stringBuilder.Append("<TR><TD colspan=\"3\" class=\"ms-partline\"  style=\"height: 1px;\"><img src=\"" + SafeGetResourceFileUrl(ResourceFileContext.SharedImage, "blank.gif") + "\" alt=\"\" width=\"1\" height=\"1\"></TD></TR>");
				if (flag2)
				{
					stringBuilder.Append("<TR><TD></td>");
					stringBuilder.Append("<td colspan=2 nowrap class='ms-addnew' style='white-space: nowrap'><nobr><img src='/_layouts/images/rect.gif' alt=''>&nbsp;");
					string text = GenerateHtmlElementID("_addNewQuickLink");
					stringBuilder.Append("<A class='ms-addnew' id =\"" + text + "\" href=");
					string urlAttributeToEncode = PersonalSpaceGlobal.EnsureTrailingSlash(mySitePortalUrl) + "_layouts/QuickLinks.aspx";
					stringBuilder.Append(SPHttpUtility.HtmlUrlAttributeEncode(urlAttributeToEncode));
					stringBuilder.Append("?");
					stringBuilder.Append("Mode");
					stringBuilder.Append("=");
					stringBuilder.Append(m_LinkProvider.LinkMode);
					stringBuilder.Append(">");
					stringBuilder.Append(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(m_LinkProvider.CreateNewLocId)));
					stringBuilder.Append("</A>");
					stringBuilder.Append("</nobr></TD></TR>");
				}
				if (flag)
				{
					stringBuilder.Append("<TR><TD></td>");
					stringBuilder.Append("<td colspan=2 nowrap class='ms-addnew' style='white-space: nowrap'><nobr><img src='/_layouts/images/rect.gif' alt=''>&nbsp;");
					string text2 = GenerateHtmlElementID("_showMoreQuickLink");
					stringBuilder.Append("<A class='ms-addnew' id=\"" + text2 + "\" href=\"");
					stringBuilder.Append(SPHttpUtility.HtmlUrlAttributeEncode(m_LinkProvider.GetDetailLink()));
					stringBuilder.Append("\">");
					stringBuilder.Append(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(m_LinkProvider.AdminPageLocId)));
					stringBuilder.Append("</A>");
					stringBuilder.Append("</nobr></TD></TR>");
				}
			}
			string result = stringBuilder.ToString();
			ReleaseStringBuilder(stringBuilder);
			return result;
		}
		return base.GenerateHtmlResultFooter();
	}
}
