using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ManageResultSources : SearchObjectAdminPageBase, IPostBackEventHandler
{
	private const string UpgradeWithRedirectPostParam = "upgrade=";

	protected PageLevelError pageLevelError;

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected Literal pageDescription;

	protected ManageResultSourcesControl manageResultSources;

	protected override bool IsSiteSettingsUpgradeRequired()
	{
		return true;
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(Page.Request, "request");
		if (!_PageLevel.HasValue)
		{
			ErrorUtility.RedirectToStandardErrorPage(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncorrectSearchObjectLevel), new object[1] { string.Empty }));
			return;
		}
		manageResultSources.objectOwner = _PageOwner;
		if (_PageLevel.Value == SearchObjectLevel.Ssa)
		{
			manageResultSources.ssa = _SearchApplication as SearchServiceApplication;
			manageResultSources.editPageWithLevel = SearchApplicationAdminPageBase.AddSearchApplicationParameterToUrl("EditResultSourceSSA.aspx?" + base.PageLevelParam, _SearchApplication as SearchServiceApplication);
		}
		else
		{
			manageResultSources.ssaProxy = _SearchApplication as SearchServiceApplicationProxy;
			manageResultSources.editPageWithLevel = "EditResultSource.aspx?" + base.PageLevelParam;
		}
	}

	protected override void OnLoad(EventArgs args)
	{
		base.OnLoad(args);
		if (_PageLevel.Value == SearchObjectLevel.Ssa)
		{
			SearchServiceApplication searchServiceApplication = _SearchApplication as SearchServiceApplication;
			pageTitle.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultSourcesSSA_PageTitle_Text), new object[1] { searchServiceApplication.Name }));
			pageHeader.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultSourcesSSA_PageTitle_Text), new object[1] { searchServiceApplication.Name }));
			string text = string.Format(CultureInfo.InvariantCulture, "{0}?{1}={{{2}}}", new object[3]
			{
				"viewscopes.aspx",
				"appid",
				searchServiceApplication.Id.ToString()
			});
			pageDescription.Text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultSources_Description_Clickable_Label), new object[1] { text });
		}
		else
		{
			pageTitle.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultSources_PageTitle_Text));
			pageHeader.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultSources_PageTitle_Text));
			if (_PageLevel.Value != SearchObjectLevel.SPSiteSubscription)
			{
				string scriptLiteralToEncode = "viewscopes.aspx";
				pageDescription.Text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultSources_Description_Clickable_Label), new object[1] { "javascript:UpgradeSiteSettingsWithRedirect('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "');" });
			}
		}
	}

	public void RaisePostBackEvent(string eventArgument)
	{
		if (!string.IsNullOrEmpty(eventArgument) && eventArgument.StartsWith("upgrade=", StringComparison.OrdinalIgnoreCase))
		{
			string redirectLink = eventArgument.Remove(0, "upgrade=".Length);
			UpgradeSiteSettingsWithRedirect(redirectLink, SPRedirectFlags.RelativeToLayoutsPage | SPRedirectFlags.DoNotEncodeUrl);
		}
	}
}
