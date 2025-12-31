using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialAnnouncementManager", ServerTypeId = "9AE5A81A-A594-4EA0-A093-10B1B4053E61")]
public static class SPSocialAnnouncementManager
{
	[ClientCallableMethod(OperationType = OperationType.Read)]
	public static List<TileData> GetCurrentAnnouncements(Uri url)
	{
		if (url != null)
		{
			using SPSite sPSite = new SPSite(url.AbsoluteUri);
			if (sPSite != null)
			{
				if (!SPSite.ValidateDomainCompatibility(SPContext.Current.Site, sPSite))
				{
					ULS.SendTraceTag(2961756u, ULSCat.msoulscat_SPS_AnnouncementTiles, ULSTraceLevel.Medium, "AnnouncementTiles GetCurrentAnnouncements failed in ValidateDomainCompatibility");
					throw new InvalidOperationException();
				}
				using SPWeb web = sPSite.OpenWeb();
				return GetCurrentAnnouncements(web);
			}
		}
		return null;
	}

	internal static List<TileData> GetCurrentAnnouncements(SPWeb web)
	{
		List<TileData> list = new List<TileData>();
		if (web == null)
		{
			return null;
		}
		using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
		{
			try
			{
				string announcementTilesListUrl = GetAnnouncementTilesListUrl(web);
				SPList list2 = web.GetList(announcementTilesListUrl);
				if (list2 == null)
				{
					return null;
				}
				SPQuery sPQuery = new SPQuery();
				sPQuery.RowLimit = 5u;
				sPQuery.Query = "<Where><And><Or><IsNull><FieldRef Name=\"StartDate\" /></IsNull><Leq><FieldRef Name=\"StartDate\" /><Value Type=\"DateTime\"><Today /></Value></Leq></Or><Or><IsNull><FieldRef Name=\"EndDate\" /></IsNull><Geq><FieldRef Name=\"EndDate\" /><Value Type=\"DateTime\"><Today /></Value></Geq></Or></And></Where><OrderBy Override=\"TRUE\"><FieldRef Name=\"Priority\" Ascending=\"True\"/><FieldRef Name=\"Created\" Ascending=\"False\"/></OrderBy>";
				sPQuery.ViewFields = "<FieldRef Name=\"Title\"/><FieldRef Name=\"Description\"/><FieldRef Name=\"LinkLocation\"/><FieldRef Name=\"BackgroundImageLocation\"/>";
				SPListItemCollection items = list2.GetItems(sPQuery);
				int num = 1;
				foreach (SPListItem item2 in items)
				{
					int iD = int.Parse(item2["ID"].ToString(), CultureInfo.InvariantCulture);
					object obj = item2["Title"];
					object obj2 = item2["Description"];
					string urlFromListItemField = GetUrlFromListItemField(item2["BackgroundImageLocation"]);
					string urlFromListItemField2 = GetUrlFromListItemField(item2["LinkLocation"]);
					TileData tileData = new TileData();
					tileData.ID = iD;
					tileData.Title = obj?.ToString();
					tileData.Description = obj2?.ToString();
					tileData.BackgroundImageLocation = urlFromListItemField;
					tileData.LinkLocation = urlFromListItemField2;
					tileData.TileOrder = num;
					tileData.LaunchBehavior = TileLaunchBehavior.NewTab;
					TileData item = tileData;
					num = checked(num + 1);
					list.Add(item);
				}
			}
			catch (UnauthorizedAccessException ex)
			{
				ULS.SendTraceTag(2961757u, ULSCat.msoulscat_SPS_AnnouncementTiles, ULSTraceLevel.High, "AnnouncementTiles GetCurrentAnnouncements failed: Access denied - Exception [" + ex.ToString() + "]");
			}
			catch (FileNotFoundException ex2)
			{
				ULS.SendTraceTag(2961758u, ULSCat.msoulscat_SPS_AnnouncementTiles, ULSTraceLevel.High, "AnnouncementTiles GetCurrentAnnouncements failed: List not found - Exception [" + ex2.ToString() + "]");
				return null;
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(2961759u, ULSCat.msoulscat_SPS_AnnouncementTiles, ULSTraceLevel.High, "AnnouncementTiles GetCurrentAnnouncements failed: Exception [" + ex3.ToString() + "]");
				throw;
			}
		}
		return list;
	}

	internal static string GetAnnouncementTilesListUrl(SPWeb web)
	{
		return SPUrlUtility.CombineUrl(web.Url, "Lists/AnnouncementTiles");
	}

	private static string GetUrlFromListItemField(object field)
	{
		if (field == null)
		{
			return null;
		}
		return new SPFieldUrlValue((string)field)?.Url;
	}
}
