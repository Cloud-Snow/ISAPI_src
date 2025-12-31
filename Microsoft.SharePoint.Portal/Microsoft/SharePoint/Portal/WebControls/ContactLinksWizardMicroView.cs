using System;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Xml.Serialization;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:portal:contactlinkswizard")]
public class ContactLinksWizardMicroView : PrivacyItemWizardMicroView
{
	public ContactLinksWizardMicroView()
		: base(new ContactLinkProvider())
	{
		base.ResultListID = "SPS_CLMWIZ";
	}

	protected override void OnInit(object sender, EventArgs e)
	{
		base.ColumnWidths = "40%;";
		base.ColumnWidths += "20%;";
		base.ColumnWidths += "20%;";
		base.ColumnWidths += "20%;";
		base.ColumnDisplayNames = StringResourceManager.GetString(LocStringId.QuickLinks_PersonTitle_Text) + "; ";
		base.ColumnDisplayNames = base.ColumnDisplayNames + StringResourceManager.GetString(LocStringId.QuickLinks_IsPublicColumn_Text) + "; ";
		base.ColumnDisplayNames = base.ColumnDisplayNames + StringResourceManager.GetString(LocStringId.MyPage_InWorkGroup_Text) + "; ";
		base.ColumnDisplayNames = base.ColumnDisplayNames + string.Empty + "; ";
		base.ColumnURIs = "Title; ";
		base.ColumnURIs += "Privacy; ";
		base.ColumnURIs += "Group; ";
		base.ColumnURIs += "Edit; ";
		base.LocIdForNoResults = LocStringId.UserProfileViewer_ContactLinks_MyNoResults_Text;
		base.ColumnNumberForEachItem = 4;
		IconColumnWidth = "13px";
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
			GenerateHtmlForWorkGroup(oneDataRow, strbColumnHtml);
			break;
		case 3:
			GenerateHtmlForEditButton(oneDataRow, strbColumnHtml, "Person");
			break;
		default:
			base.GenerateHtmlForRowColumn(oneDataRow, strbColumnHtml, iColumn);
			break;
		}
	}

	protected void GenerateHtmlForWorkGroup(DataRow oneDataRow, StringBuilder strbColumnHtml)
	{
		int num = (int)oneDataRow["LinkID"];
		string text = "editWkgrp_" + num.ToString(NumberFormatInfo.CurrentInfo);
		bool flag = (bool)oneDataRow["LinkUserIdIsWorkgroup"];
		if (SPRequestParameterUtility.GetValue<string>(Page.Request, text, SPRequestParameterSource.Form) != null)
		{
			try
			{
				flag = SPRequestParameterUtility.GetValue<string>(Page.Request, text, SPRequestParameterSource.Form) == "1";
			}
			catch
			{
			}
		}
		strbColumnHtml.Append("<div id='t_");
		strbColumnHtml.Append(HttpEncodingUtility.HtmlAttributeEncode("editWkgrp_" + num.ToString(NumberFormatInfo.CurrentInfo)));
		strbColumnHtml.Append("'>");
		strbColumnHtml.Append(flag ? StringResourceManager.GetString(LocStringId.MultiForm_Yes_Text) : StringResourceManager.GetString(LocStringId.MultiForm_No_Text));
		strbColumnHtml.Append("</div>");
		strbColumnHtml.Append("<select name='");
		strbColumnHtml.Append(HttpEncodingUtility.HtmlAttributeEncode(text));
		strbColumnHtml.Append("' id='");
		strbColumnHtml.Append(HttpEncodingUtility.HtmlAttributeEncode(text));
		strbColumnHtml.Append("' style='display:none'>");
		strbColumnHtml.Append("<option value='1'");
		strbColumnHtml.Append(flag ? " selected" : "");
		strbColumnHtml.Append(">");
		strbColumnHtml.Append(StringResourceManager.GetString(LocStringId.MultiForm_Yes_Text));
		strbColumnHtml.Append("</option>");
		strbColumnHtml.Append("<option value='0'");
		strbColumnHtml.Append((!flag) ? " selected" : "");
		strbColumnHtml.Append(">");
		strbColumnHtml.Append(StringResourceManager.GetString(LocStringId.MultiForm_No_Text));
		strbColumnHtml.Append("</option>");
		strbColumnHtml.Append("</select>");
	}
}
