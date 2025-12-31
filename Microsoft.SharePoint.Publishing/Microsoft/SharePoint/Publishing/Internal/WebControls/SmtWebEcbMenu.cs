using System;
using System.Globalization;
using System.Text;
using System.Web.UI;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class SmtWebEcbMenu : SmtEcbMenu
{
	private const string WebMenuTemplate = "WebMenuTemplate";

	private const string WebNewSiteUrl = "WebNewSiteUrl";

	private const string WebNewSiteVariationUrl = "WebNewSiteVariationUrl";

	private const string WebNewListUrl = "WebNewListUrl";

	private const string WebPropertiesUrl = "WebPropertiesUrl";

	private const string OpenRecycleBin = "OpenRecycleBin";

	private const string WebPeopleSettingsUrl = "WebPeopleSettingsUrl";

	private const string WebPermissionsUrl = "WebPermissionsUrl";

	private const string WebTitleUrl = "WebTitleUrl";

	private const string WebNewPageUrl = "WebNewPageUrl";

	private const string WebExportUrl = "WebExportUrl";

	private const string WebImportUrl = "WebImportUrl";

	internal SmtWebEcbMenu(Control ownerControl, ISmtPageControl smtPageControl, ObjectSerializer treeViewObject, ObjectSerializer treeViewObjectParent, string menuPrefix)
		: base(ownerControl, smtPageControl, treeViewObject, treeViewObjectParent)
	{
		base.TemplateId = menuPrefix + "WebMenuTemplate";
	}

	protected override void setupTypeSpecificMenu()
	{
		base.setupTypeSpecificMenu();
		StringBuilder stringBuilder = new StringBuilder(1024);
		SPWeb web = treeViewObject.Web;
		ICachedArea cachedArea = CacheManagerFactory.GetManagerForContextSite().ObjectFactory.CreateObject(PublishingWeb.GetPublishingWeb(web));
		bool isArea = cachedArea.IsArea;
		bool flag = cachedArea.UserHasRights(SPContext.Current.Web, SPBasePermissions.AddListItems);
		bool flag2 = cachedArea.UserHasRights(SPContext.Current.Web, SPBasePermissions.ManageSubwebs);
		bool flag3 = cachedArea.UserHasRights(SPContext.Current.Web, SPBasePermissions.ManageWeb);
		if (!flag || !isArea)
		{
			stringBuilder.Append("OLWebNewPage,");
		}
		if (!flag2)
		{
			stringBuilder.Append("OLWebNewSite,");
		}
		bool hideNewVariationSite = true;
		bool flag4 = true;
		if (isArea)
		{
			PublishingWeb pubWeb = PublishingWeb.GetPublishingWeb(web);
			if (pubWeb.IsMarkedAsInVariationSourceHierarchy)
			{
				string siteUrl = SPContext.Current.Site.Url;
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					using SPSite site = new SPSite(siteUrl);
					CachedVariationSettings variationSettings = CachedVariationSettings.CreateVariationSettings(site);
					hideNewVariationSite = pubWeb.IsVariationTopWeb(variationSettings, checkStandalone: false);
				});
			}
			flag4 = !pubWeb.IsInVariationHierarchy || pubWeb.IsMarkedAsInVariationSourceHierarchy;
		}
		if (flag4 || !isArea || !flag3)
		{
			stringBuilder.Append("OLWebExport,OLWebImport,");
		}
		else if (!flag)
		{
			stringBuilder.Append("OLWebImport,");
		}
		if (hideNewVariationSite || !flag2)
		{
			stringBuilder.Append("OLWebNewSiteVariation,");
		}
		if (!cachedArea.UserHasRights(SPContext.Current.Web, SPBasePermissions.ManageLists))
		{
			stringBuilder.Append("OLWebNewList,");
		}
		if (!cachedArea.UserHasRights(SPContext.Current.Web, SPBasePermissions.ManagePermissions))
		{
			stringBuilder.Append("OLWebPermissions,");
		}
		if (!flag3 || string.IsNullOrEmpty(cachedArea.ParentID))
		{
			stringBuilder.Append("OLWebDelete,OLWebMove,");
			if (!flag3)
			{
				stringBuilder.Append("OLWebSettings,OLWebPeople,OLWebTitle,");
			}
		}
		if (web.IsRootWeb || !web.UserIsSiteAdmin)
		{
			stringBuilder.Append("OLWebCopy");
		}
		base.TokenNamesAndValues.Add("WebNewSiteUrl", SmtUrlGenerator.GetCreateSiteLink(web));
		base.TokenNamesAndValues.Add("WebNewSiteVariationUrl", SmtUrlGenerator.GetCreateSiteVariationLink(web));
		base.TokenNamesAndValues.Add("WebNewListUrl", SmtUrlGenerator.GetCreateListLink(web));
		base.TokenNamesAndValues.Add("WebNewPageUrl", SmtUrlGenerator.GetCreatePublishingWebNewPageLink(web.ServerRelativeUrl));
		base.TokenNamesAndValues.Add("WebPropertiesUrl", SmtUrlGenerator.GetWebPropertiesLink(web));
		base.TokenNamesAndValues.Add("OpenRecycleBin", string.Format(CultureInfo.InvariantCulture, "javascript:window.open('{0}');", new object[1] { SmtUrlGenerator.GetRecycleBinLink(web) }));
		base.TokenNamesAndValues.Add("WebPeopleSettingsUrl", SmtUrlGenerator.GetWebPeopleSettingsLink(web));
		base.TokenNamesAndValues.Add("WebPermissionsUrl", SmtUrlGenerator.GetWebPermissionsLink(web));
		base.TokenNamesAndValues.Add("WebTitleUrl", SmtUrlGenerator.GetWebEditTitleLink(web));
		if (stringBuilder.Length > 0)
		{
			string text = stringBuilder.ToString().Trim();
			int length = (text.EndsWith(",", StringComparison.OrdinalIgnoreCase) ? text.LastIndexOf(",", StringComparison.OrdinalIgnoreCase) : text.Length);
			string hiddenMenuItemIds = text.Substring(0, length);
			base.HiddenMenuItemIds = hiddenMenuItemIds;
		}
	}
}
