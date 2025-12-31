using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ExcelProfilePageGoBackButton : Control
{
	protected override void OnPreRender(EventArgs e)
	{
		HyperLink hyperLink = new HyperLink();
		hyperLink.CssClass = "ms-lsmin ms-vb";
		if (string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(Page.Request, "ListId")))
		{
			hyperLink.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.ExcelProfilePage_GoBack_Link_Title_Text));
			hyperLink.NavigateUrl = "/";
		}
		else
		{
			try
			{
				Guid value = SPRequestParameterUtility.GetValue<Guid?>(Page.Request, "ListId").Value;
				SPWeb web = SPContext.Current.Web;
				SPList sPList = web.Lists[value];
				hyperLink.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ExcelProfilePage_GoBackTo_Link_Title_Text), new object[1] { sPList.Title }));
				hyperLink.NavigateUrl = sPList.DefaultViewUrl;
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(897086307u, ULSCat.msoulscat_excelprofilepage_cs, ULSTraceLevel.High, "Failed to get the list with listId: {0}, exception {1}", SPRequestParameterUtility.GetValue<string>(Page.Request, "ListId"), ex.ToString());
			}
			catch (SPException ex2)
			{
				ULS.SendTraceTag(897086308u, ULSCat.msoulscat_excelprofilepage_cs, ULSTraceLevel.High, "Failed to get the list with listId: {0}, exception {1}", SPRequestParameterUtility.GetValue<string>(Page.Request, "ListId"), ex2.ToString());
			}
		}
		Controls.Add(hyperLink);
	}
}
