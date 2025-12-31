using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class DeleteCatalogSourcePage : BasePublishingPage
{
	protected Label cleanUpItemsText;

	protected Label cleanUpSourceText;

	protected override void OnLoad(EventArgs e)
	{
		if (base.IsPostBack)
		{
			return;
		}
		ScriptLink.RegisterOnDemand(Page, "SP.UI.Dialog.js", localizable: false);
		ScriptLink.RegisterOnDemand(Page, "SP.js", localizable: false);
		ScriptLink.RegisterOnDemand(Page, "SP.UI.Rte.js", localizable: false);
		string text = SPUtility.ConcatUrls(base.Site.Url, SPUtility.ConcatUrls(SPUtility.GetLayoutsFolder(base.Site), "manageresultsources.aspx?level=spsite"));
		string text2 = base.Request.QueryString.Get("id");
		if (!string.IsNullOrEmpty(text2))
		{
			CatalogConnectionManager catalogConnectionManager = new CatalogConnectionManager(base.Site);
			CatalogConnectionSettings catalogConnectionSettings = catalogConnectionManager.GetCatalogConnectionSettings(text2);
			if (catalogConnectionSettings != null)
			{
				if (!catalogConnectionSettings.RewriteCatalogItemUrls || string.IsNullOrEmpty(catalogConnectionSettings.CatalogItemUrlRewriteTemplate))
				{
					cleanUpItemsText.Text = (string)GetGlobalResourceObject("cms", "ib_catalogdiscovery_deletecatalog_cleanup1");
				}
				else
				{
					cleanUpItemsText.Text = string.Format(CultureInfo.CurrentUICulture, (string)GetGlobalResourceObject("cms", "ib_catalogdiscovery_deletecatalog_cleanup1withrewrite"), new object[1] { catalogConnectionSettings.CatalogItemUrlRewriteTemplate });
				}
				if (catalogConnectionSettings.ResultSourceId != Guid.Empty)
				{
					text = SPUtility.ConcatUrls(base.Site.Url, SPUtility.ConcatUrls(SPUtility.GetLayoutsFolder(base.Site), "EditResultSource.aspx")) + "?level=spsite&sourceid=" + SPHttpUtility.UrlKeyValueEncode(catalogConnectionSettings.ResultSourceId.ToString());
				}
			}
		}
		cleanUpSourceText.Text = string.Format(CultureInfo.CurrentUICulture, (string)GetGlobalResourceObject("cms", "ib_catalogdiscovery_deletecatalog_cleanup2"), new object[1] { text });
		base.OnLoad(e);
	}
}
