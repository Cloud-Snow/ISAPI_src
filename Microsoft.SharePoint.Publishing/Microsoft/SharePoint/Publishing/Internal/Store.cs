using System;
using System.Globalization;
using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Publishing.Internal;

internal static class Store
{
	internal static SPListCollection GetListCollection(SPWeb web)
	{
		return web.Lists;
	}

	internal static SPWeb GetParentWeb(SPWeb web)
	{
		return web.ParentWeb;
	}

	internal static SPList GetListIfExists(SPListCollection lists, string listName)
	{
		SPList result = null;
		try
		{
			result = lists[listName];
		}
		catch (ArgumentException)
		{
		}
		return result;
	}

	internal static SPList GetListByUrl(SPWeb web, string listUrlName)
	{
		CommonUtilities.ConfirmNotNull(web, "web");
		CommonUtilities.ConfirmNotNullOrEmpty(listUrlName, "listUrlName");
		string strUrl = CommonUtilities.ConcatUrls(web.Url, listUrlName);
		return web.GetList(strUrl);
	}

	internal static SPWebService GetAdminWssService()
	{
		SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
		return (SPWebService)local.Parent;
	}

	internal static SPSite GetAdminSite()
	{
		SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
		SPSiteCollection sites = local.Sites;
		return sites[0];
	}

	internal static SPWeb GetAdminRootWeb()
	{
		SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
		SPSiteCollection sites = local.Sites;
		return sites[0].RootWeb;
	}

	internal static bool IsAdminRootWeb(SPWeb web)
	{
		CommonUtilities.ConfirmNotNull(web, "web");
		if (web.IsRootWeb)
		{
			using (SPSite sPSite = GetAdminSite())
			{
				SPWeb rootWeb = sPSite.RootWeb;
				return web.ID == rootWeb.ID;
			}
		}
		return false;
	}

	internal static SPWeb GetRootWeb(SPWeb web)
	{
		if (web.IsRootWeb)
		{
			return web;
		}
		return web.Site.RootWeb;
	}

	internal static bool GetBooleanFromWssBooleanFieldValue(object fieldValue)
	{
		if (fieldValue == null)
		{
			return false;
		}
		int num = int.Parse(fieldValue.ToString(), NumberStyles.Number, CultureInfo.InvariantCulture);
		return num != 0;
	}

	internal static object GetWssBooleanFieldValueFromBoolean(bool boolValue)
	{
		int num = (boolValue ? 1 : 0);
		return num;
	}
}
