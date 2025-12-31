using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SchemaAdminPageBase : SearchObjectAdminPageBase
{
	protected bool UseSimpleSchemaUI;

	internal Microsoft.Office.Server.Search.Administration.SchemaManager SchemaManager;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SchemaManager = new Microsoft.Office.Server.Search.Administration.SchemaManager(_SearchApplication, new Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker(), _PageOwner);
		SearchServiceApplicationProxy searchServiceApplicationProxy = (SearchServiceApplicationProxy)_SearchApplication;
		UseSimpleSchemaUI = searchServiceApplicationProxy.GetCachedSearchServiceApplicationInfo().UseSimpleSchemaUI;
	}

	protected string FormatPageUrl(string baseUrl)
	{
		if (baseUrl == null)
		{
			throw new ArgumentNullException(baseUrl);
		}
		if (_PageLevel == SearchObjectLevel.SPSiteSubscription)
		{
			baseUrl = "ta_" + baseUrl;
		}
		int num = baseUrl.IndexOf("?", StringComparison.OrdinalIgnoreCase);
		if (num > -1)
		{
			return string.Format(CultureInfo.InvariantCulture, "{0}&{1}", new object[2] { baseUrl, base.PageLevelParam });
		}
		return string.Format(CultureInfo.InvariantCulture, "{0}?{1}", new object[2] { baseUrl, base.PageLevelParam });
	}
}
