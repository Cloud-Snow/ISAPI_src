using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Publishing;

internal sealed class MigrationUrlMap
{
	private static Dictionary<string, string> siteUrlMap;

	private static object creationLock = new object();

	internal static Dictionary<string, string> GetUrlMap(string requestUrl)
	{
		CommonUtilities.ConfirmNotNullOrEmptyString(requestUrl, "requestUrl");
		if (siteUrlMap == null)
		{
			lock (creationLock)
			{
				if (siteUrlMap == null)
				{
					ULS.SendTraceTag(909260149u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Initializes Migration URL map. Triggered by request url {0}", requestUrl);
					siteUrlMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						SPWebApplication sPWebApplication = SPWebApplication.Lookup(new Uri(requestUrl));
						if (sPWebApplication != null && !(sPWebApplication is SPAdministrationWebApplication))
						{
							PopulateMapForWebApplication(sPWebApplication);
						}
						ULS.SendTraceTag(909260150u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Initialization of Migration URL map is done.");
					});
				}
			}
		}
		return siteUrlMap;
	}

	private static void PopulateMapForWebApplication(SPWebApplication webApplication)
	{
		CommonUtilities.ConfirmNotNull(webApplication, "webApplication");
		SPSite sPSite = null;
		try
		{
			foreach (SPSite site in webApplication.Sites)
			{
				sPSite = site;
				using (SPWeb sPWeb = site.RootWeb)
				{
					SPList sPList = null;
					try
					{
						SPListCollection lists = sPWeb.Lists;
						sPList = lists[MigrationUrlRedirection.UrlRedirectListName];
						ULS.SendTraceTag(909260151u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Site {0} is a migrated site with UrlRedirection enabled.", site.Url);
					}
					catch (ArgumentException)
					{
						goto end_IL_0035;
					}
					Guid sourceFieldGuid = sPList.Fields["Source"].Id;
					Guid destFieldGuid = sPList.Fields["Destination"].Id;
					ContentIterator contentIterator = new ContentIterator();
					string key;
					contentIterator.ProcessListItems(sPList, delegate(SPListItem item)
					{
						key = CommonUtilities.GetTextFieldValue(item, sourceFieldGuid);
						if (!siteUrlMap.ContainsKey(key))
						{
							siteUrlMap.Add(key, CommonUtilities.GetUrlFieldValue(item, destFieldGuid));
						}
					}, null);
					goto IL_00e3;
					end_IL_0035:;
				}
				continue;
				IL_00e3:
				if (sPSite != null)
				{
					sPSite.Close();
					sPSite = null;
				}
			}
		}
		finally
		{
			if (sPSite != null)
			{
				sPSite.Close();
				sPSite = null;
			}
		}
	}
}
