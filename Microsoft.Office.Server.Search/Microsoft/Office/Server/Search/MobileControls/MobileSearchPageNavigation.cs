using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.MobileControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class MobileSearchPageNavigation : SPMobileLinkNavigation
{
	internal const string EnhancedSearchId = "4750C984-7721-4feb-BE61-C660C6190D43";

	protected override string PageFileName => "mobilesearch.aspx";

	protected override bool DisplayNavigation
	{
		get
		{
			SPContext context = SPContext.GetContext(Context);
			if (context == null || context.Site == null)
			{
				return false;
			}
			SPWebApplication webApplication = context.Site.WebApplication;
			Guid featureId = new Guid("4750C984-7721-4feb-BE61-C660C6190D43");
			if (webApplication != null && webApplication.Features != null && webApplication.Features[featureId] != null)
			{
				string absolutePath = SPAlternateUrl.ContextUri.AbsolutePath;
				if (!absolutePath.EndsWith(PageFileName, StringComparison.OrdinalIgnoreCase) && IsSearchServiceAvailable)
				{
					return true;
				}
			}
			return false;
		}
	}

	public override string Text
	{
		get
		{
			if (string.IsNullOrEmpty(base.Text))
			{
				base.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.MobileSearch_NavigationText);
			}
			return base.Text;
		}
	}

	public override string AccessKey
	{
		get
		{
			if (string.IsNullOrEmpty(base.AccessKey))
			{
				base.AccessKey = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.MobileSearch_NavigationAccessKey);
			}
			return base.AccessKey;
		}
	}

	private static bool IsSearchServiceAvailable
	{
		get
		{
			SearchServiceApplicationProxy searchServiceApplicationProxy = null;
			try
			{
				searchServiceApplicationProxy = Microsoft.Office.Server.Search.Internal.UI.MobileSearchCommon.GetSearchServiceApplicationProxy();
			}
			catch (SearchServiceNotFoundException)
			{
				return false;
			}
			if (searchServiceApplicationProxy == null)
			{
				return false;
			}
			return true;
		}
	}

	internal static string GetPageUrl(string pageFileName, SPWeb web)
	{
		if (string.IsNullOrEmpty(pageFileName) || web == null)
		{
			return string.Empty;
		}
		string urlToEncode = SPMobileUtility.GetApplicationPath(web) + pageFileName;
		return SPHttpUtility.UrlPathEncode(urlToEncode, allowHashParameter: true, encodeUnicodeCharacters: true);
	}

	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	protected override string GenerateUrl()
	{
		return GetPageUrl(PageFileName, Web);
	}

	public MobileSearchPageNavigation()
	{
	}
}
