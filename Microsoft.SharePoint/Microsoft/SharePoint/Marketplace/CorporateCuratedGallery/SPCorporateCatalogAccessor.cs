using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Marketplace.OfficeProxy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Marketplace.CorporateCuratedGallery;

internal class SPCorporateCatalogAccessor : IDisposable, ISPCorporateCatalogAccessor
{
	internal class SPAppStateFilter
	{
		private ISPCorporateCatalogAccessor corporateCatalogAccessor;

		private List<InternalAppStateInfo> allAppStateInfoCollection = new List<InternalAppStateInfo>();

		private string pagingInfo;

		private bool endOfCatalog;

		internal SPAppStateFilter(ISPCorporateCatalogAccessor corporateCatalogAccessor)
		{
			if (corporateCatalogAccessor == null)
			{
				SPUtility.ThrowArgumentExceptionWithTraceTag(1975811u, ULSCat.msoulscat_WSS_AppMarketplace, "corporateCatalogAccessor", typeof(ArgumentNullException));
			}
			this.corporateCatalogAccessor = corporateCatalogAccessor;
		}

		private List<InternalAppStateInfo> GetAppStatesCollectionOfNextProductId()
		{
			List<InternalAppStateInfo> list = new List<InternalAppStateInfo>();
			InternalAppStateInfo internalAppStateInfo = null;
			Guid guid = Guid.Empty;
			while ((internalAppStateInfo = GetCurrentAppStateInfo()) != null && (guid == Guid.Empty || internalAppStateInfo.ProductIdAsGuid == guid))
			{
				if (guid == Guid.Empty)
				{
					guid = internalAppStateInfo.ProductIdAsGuid;
				}
				list.Add(internalAppStateInfo);
				RemoveCurrentAppStateInfo();
			}
			return list;
		}

		private void RemoveCurrentAppStateInfo()
		{
			if (allAppStateInfoCollection.Count > 0)
			{
				allAppStateInfoCollection.RemoveAt(0);
			}
		}

		private InternalAppStateInfo GetCurrentAppStateInfo()
		{
			InternalAppStateInfo result = null;
			if (allAppStateInfoCollection.Count == 0 && !endOfCatalog)
			{
				allAppStateInfoCollection.AddRange(corporateCatalogAccessor.GetAppStates(ref pagingInfo));
				if (pagingInfo == null)
				{
					endOfCatalog = true;
				}
			}
			if (allAppStateInfoCollection.Count != 0)
			{
				result = allAppStateInfoCollection[0];
			}
			else
			{
				endOfCatalog = true;
			}
			return result;
		}

		internal List<InternalAppStateInfo> GetAppStates()
		{
			List<InternalAppStateInfo> list = new List<InternalAppStateInfo>();
			List<InternalAppStateInfo> appStatesCollectionOfNextProductId = GetAppStatesCollectionOfNextProductId();
			while (appStatesCollectionOfNextProductId.Count > 0)
			{
				appStatesCollectionOfNextProductId.Sort((InternalAppStateInfo first, InternalAppStateInfo second) => second.Version.CompareTo(first.Version));
				list.Add(appStatesCollectionOfNextProductId[0]);
				appStatesCollectionOfNextProductId = GetAppStatesCollectionOfNextProductId();
			}
			return list;
		}
	}

	private class AppMetadataKey
	{
		internal Guid ProductId { get; set; }

		internal string Version { get; set; }

		internal bool IsDefaultAppMetadataLocale { get; set; }
	}

	private class AppMetadataKeyComparer : IComparer<AppMetadataKey>
	{
		public int Compare(AppMetadataKey key1, AppMetadataKey key2)
		{
			if (key1.ProductId != key2.ProductId)
			{
				return key1.ProductId.CompareTo(key2.ProductId);
			}
			if (!string.Equals(key1.Version, key2.Version, StringComparison.OrdinalIgnoreCase))
			{
				return string.Compare(key1.Version, key2.Version, StringComparison.OrdinalIgnoreCase);
			}
			return key1.IsDefaultAppMetadataLocale.CompareTo(key2.IsDefaultAppMetadataLocale);
		}
	}

	private const string OpEq = "Eq";

	private const string OpContains = "Contains";

	private const string OpBeginsWith = "BeginsWith";

	private const string TypeNote = "Note";

	private const string TypeText = "Text";

	private const string TypeBoolean = "Boolean";

	private const string TypeChoice = "Choice";

	private const string Yes = "1";

	private const string No = "0";

	private const string OperationFormat = "<{0}><FieldRef ID='{1}'/><Value Type='{2}'>{3}</Value></{0}>";

	private const string OrderByFormat = "<OrderBy><FieldRef ID='{0}' Ascending = '{1}'/></OrderBy>";

	private const string FieldrefByNameFormat = "<FieldRef Name='{0}' />";

	private const string FieldrefByIDFormat = "<FieldRef ID='{0}' />";

	private const string ViewAttributeRecursiveScope = "Scope=\"Recursive\"";

	private const string xpathToChoice = "/Field/CHOICES/CHOICE";

	private static string ViewFieldsForAppMetadataDetails = GetViewFieldsXml(SPCorporateCatalogAppMetadataDetail.FieldIds);

	private static string ViewFieldsForAppMetadata = GetViewFieldsXml(SPCorporateCatalogAppMetadata.FieldIds);

	private static string ViewFieldsForAppState = GetViewFieldsXml(InternalAppStateInfo.FieldIds);

	private Guid hostSiteId;

	private Guid corporateCatalogId;

	private SPSite site;

	private SPList corporateCatalog;

	private SPWeb clientWeb;

	private Guid subscriptionId;

	private Guid webApplicationId;

	private SPList CorporateCatalog
	{
		get
		{
			if (corporateCatalog == null)
			{
				corporateCatalog = site.RootWeb.Lists.GetListById(corporateCatalogId, bThrowException: false);
				if (corporateCatalog == null)
				{
					ULS.SendTraceTag(407683u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "A Corporate Catalog does not exist on the hosting site {0}.", site.RootWeb.ServerRelativeUrl);
					throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_CorporateCatalogNotExist", corporateCatalogId, hostSiteId));
				}
			}
			return corporateCatalog;
		}
	}

	public void Dispose()
	{
		if (site != null)
		{
			site.Dispose();
			site = null;
		}
	}

	internal SPCorporateCatalogAccessor(SPWeb clientWeb)
		: this(GetGallerySettings(clientWeb), clientWeb)
	{
	}

	internal SPCorporateCatalogAccessor(SPWeb clientWeb, SPWebApplication webAppForCCG)
		: this(new SPCorporateCuratedGallerySettings(webAppForCCG), clientWeb)
	{
	}

	internal SPCorporateCatalogAccessor(SPCorporateCuratedGallerySettingsBase gallerySettings, SPWeb clientWeb)
	{
		bool flag = gallerySettings is SPTenantCorporateCuratedGallerySettings;
		if (gallerySettings.HostSiteId == Guid.Empty)
		{
			ULS.SendTraceTag(525334u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Medium, "Corporate Catalog host site has not been created for the current {0}.", flag ? "tenant" : "Web Application");
			throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_HostSiteNotExist"));
		}
		hostSiteId = gallerySettings.HostSiteId;
		corporateCatalogId = gallerySettings.CorporateCatalogId;
		this.clientWeb = clientWeb;
		try
		{
			if (clientWeb != null)
			{
				site = new SPSite(hostSiteId, clientWeb.Site.Zone);
			}
			else
			{
				site = new SPSite(hostSiteId);
			}
			if (!site.RootWeb.DoesUserHavePermissions(SPBasePermissions.ViewListItems))
			{
				ULS.SendTraceTag(1607007u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Medium, "The current user does not have the permission to access Corporate Catalog on {0}", site.Url);
				throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_AccessDenied"));
			}
			if (site.SiteSubscription != null)
			{
				subscriptionId = site.SiteSubscription.Id;
			}
			webApplicationId = site.WebApplication.Id;
		}
		catch (FileNotFoundException e)
		{
			HandleHostSiteNotExist(e, flag);
		}
		catch (DirectoryNotFoundException e2)
		{
			HandleHostSiteNotExist(e2, flag);
		}
	}

	internal static SPCorporateCuratedGallerySettingsBase GetGallerySettings(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (web.Site.SiteSubscription == null)
		{
			return new SPCorporateCuratedGallerySettings(web.Site.WebApplication);
		}
		return new SPTenantCorporateCuratedGallerySettings(web.Site);
	}

	internal static bool IsCorporateCatalogOn(SPWeb web)
	{
		SPCorporateCuratedGallerySettingsBase settings = SPCorporateCuratedGallerySettingsFactory.GetSettings(web);
		if (settings.HostSiteId != Guid.Empty)
		{
			return true;
		}
		ULS.SendTraceTag(1099724u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Medium, "Corporate Catalog has not been created for the current {0}.", (web.Site.SiteSubscription != null) ? "tenant" : "Web application");
		return false;
	}

	internal static SPSite GetCorporateCatalogSite(SPWeb web)
	{
		Guid empty = Guid.Empty;
		try
		{
			SPCorporateCuratedGallerySettingsBase settings = SPCorporateCuratedGallerySettingsFactory.GetSettings(web);
			empty = settings.HostSiteId;
		}
		catch (Exception ex)
		{
			if (web != null)
			{
				ULS.SendTraceTag(6411599u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Failed to get corporate gallery site for web {0}. {1}", web.ID, ex.ToString());
			}
			else
			{
				ULS.SendTraceTag(6411600u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "null web object passed to GetCorporateCatalogSite.");
			}
			throw;
		}
		if (empty != Guid.Empty)
		{
			return new SPSite(empty, web.Site.Zone);
		}
		return null;
	}

	internal static bool IsCorporateCatalogOn(SPWebApplication webApplication)
	{
		SPCorporateCuratedGallerySettings sPCorporateCuratedGallerySettings = new SPCorporateCuratedGallerySettings(webApplication);
		if (sPCorporateCuratedGallerySettings.HostSiteId != Guid.Empty)
		{
			return true;
		}
		ULS.SendTraceTag(2233754u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Medium, "Corporate Catalog has not been created for the current web application.");
		return false;
	}

	internal List<SPAppMetadata> GetApps(SPAppSubtype subtype, string category, CorporateCatalogSortOption sort, string keyword, uint maxApp, out bool tooManyApps)
	{
		List<SPAppMetadata> list = new List<SPAppMetadata>();
		tooManyApps = false;
		if (!SPAppSubtypeHelper.IsValidSubtype(subtype))
		{
			HandleInvalidSubtype(subtype);
		}
		else if (!SPAppSubtypeHelper.DoesExcludeAllSubtypes(subtype))
		{
			string queryString = BuildQueryForGetApps(subtype, CultureInfo.CurrentUICulture.LCID);
			IEnumerable<SPCorporateCatalogAppMetadata> enumerable = GetApps(queryString, 500u);
			if (enumerable.Count() >= 500)
			{
				tooManyApps = true;
				return list;
			}
			if (!string.IsNullOrEmpty(keyword))
			{
				enumerable = enumerable.Where((SPCorporateCatalogAppMetadata appMetadata) => ContainsString(appMetadata.Title, keyword) || ContainsString(appMetadata.ShortDescription, keyword) || ContainsString(appMetadata.Description, keyword) || ContainsString(appMetadata.Publisher, keyword));
			}
			if (!string.IsNullOrWhiteSpace(category) && !string.Equals(category, "All", StringComparison.OrdinalIgnoreCase))
			{
				enumerable = enumerable.Where((SPCorporateCatalogAppMetadata appMetadata) => appMetadata.CategoryID != null && string.Equals(appMetadata.CategoryID, category, StringComparison.CurrentCultureIgnoreCase));
			}
			enumerable = RemoveDuplicateApps(enumerable);
			enumerable = Sort(enumerable, sort);
			int num = 0;
			foreach (SPCorporateCatalogAppMetadata item in enumerable)
			{
				list.Add(item);
				num++;
				if (num > maxApp)
				{
					break;
				}
			}
		}
		return list;
	}

	internal List<SPCorporateCatalogAppMetadata> GetApps(string queryString, uint maxApp)
	{
		string text = null;
		List<SPCorporateCatalogAppMetadata> list = new List<SPCorporateCatalogAppMetadata>();
		int num = 0;
		uint num2 = maxApp;
		if (num2 > site.WebApplication.MaxItemsPerThrottledOperation)
		{
			num2 = site.WebApplication.MaxItemsPerThrottledOperation;
		}
		using (new SPMonitoredScope("SPCorporateCatalogAccessor.GetApps", TraceSeverity.Medium, new SPRequestUsageCounter()))
		{
			do
			{
				text = GetListItems(queryString, num2, ViewFieldsForAppMetadata, text, out var listItemCollection);
				if (listItemCollection == null)
				{
					continue;
				}
				foreach (SPListItem item2 in listItemCollection)
				{
					Guid guid = Guid.Empty;
					try
					{
						guid = item2.UniqueId;
						SPCorporateCatalogAppMetadata item = new SPCorporateCatalogAppMetadata(item2, clientWeb);
						list.Add(item);
						num++;
					}
					catch (Exception ex)
					{
						if (MarketplaceUtilities.IsCriticalException(ex))
						{
							ULS.SendTraceTag(2131868u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Unexpected, "Caught a critical exception reading the list item with ID {0}. {1}", guid, ex);
							throw;
						}
						ULS.SendTraceTag(2131869u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "Skip the list item with ID {0} since caught an exception while reading the item: {1}", guid, ex);
					}
				}
				if (num >= maxApp)
				{
					return list;
				}
			}
			while (text != null);
			return list;
		}
	}

	internal List<SPCorporateCatalogAppMetadata> GetAllApps(uint maxApp)
	{
		string queryString = string.Format(CultureInfo.InvariantCulture, "<Where><And>{0}{1}</And></Where>", new object[2]
		{
			GetCTypeExpression(),
			GetValidPackageExpression()
		});
		return GetApps(queryString, maxApp);
	}

	internal List<InternalAppStateInfo> GetLatestAppStates()
	{
		ULS.SendTraceTag(2127566u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Fetching the app states from the app catalog at url {0}.", SPUtility.GetFullUrl(CorporateCatalog.ParentWeb.Site, CorporateCatalog.DefaultViewUrl));
		SPAppStateFilter sPAppStateFilter = new SPAppStateFilter(this);
		List<InternalAppStateInfo> appStates = sPAppStateFilter.GetAppStates();
		ULS.SendTraceTag(2127567u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Fetched the app states from the app catalog at url {0}.", SPUtility.GetFullUrl(CorporateCatalog.ParentWeb.Site, CorporateCatalog.DefaultViewUrl));
		return appStates;
	}

	public List<InternalAppStateInfo> GetAppStates(ref string pagingInfo)
	{
		return GetAppStates(ref pagingInfo, site.WebApplication.MaxItemsPerThrottledOperation);
	}

	internal List<InternalAppStateInfo> GetAppStates(ref string pagingInfo, uint maxApp)
	{
		string queryString = string.Format(CultureInfo.InvariantCulture, "<Where>\r\n                    <And>\r\n                        <And>\r\n                            <Eq><FieldRef ID='{0}'/><Value Type='Boolean'>1</Value></Eq>\r\n                            <Eq><FieldRef ID='{1}'/><Value Type='Boolean'>1</Value></Eq>\r\n                        </And>\r\n                        <BeginsWith>\r\n                            <FieldRef ID='{2}'/>\r\n                            <Value Type='Text'>{3}</Value>\r\n                        </BeginsWith>\r\n                    </And>\r\n                </Where>\r\n                <GroupBy>\r\n                    <FieldRef ID='{4}' />\r\n                </GroupBy>", GuidConstants.StatusFieldID, GuidConstants.IsValidAppPackageFieldID, GuidConstants.ContentTypeIDFieldID, "0x01010C", GuidConstants.ProductIDFieldID);
		SPListItemCollection listItemCollection = null;
		List<InternalAppStateInfo> list = new List<InternalAppStateInfo>();
		pagingInfo = GetListItems(queryString, maxApp, ViewFieldsForAppState, pagingInfo, out listItemCollection);
		if (listItemCollection != null)
		{
			foreach (SPListItem item in listItemCollection)
			{
				InternalAppStateInfo appStateInfo = null;
				if (TryCreateAppStateInfo(item, out appStateInfo))
				{
					list.Add(appStateInfo);
					continue;
				}
				ULS.SendTraceTag(1975778u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "Cannot create app state info from the list item with id '{0}'. Skip it.", item.UniqueId);
			}
		}
		return list;
	}

	internal string GetListItems(string queryString, uint rowLimit, string viewFields, string pagingInfo, out SPListItemCollection listItemCollection)
	{
		string result = null;
		if (rowLimit < 1 || rowLimit > site.WebApplication.MaxItemsPerThrottledOperation)
		{
			ULS.SendTraceTag(1099725u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "Specified row limit {0} is out of range.", rowLimit);
			throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_RowLimitOutOfRange"));
		}
		using (new SPMonitoredScope("SPCorporateCatalogAccessor.GetListItems", TraceSeverity.Medium, new SPRequestUsageCounter()))
		{
			SPQuery sPQuery = new SPQuery();
			sPQuery.Query = queryString;
			sPQuery.RowLimit = rowLimit;
			sPQuery.ViewFieldsOnly = true;
			if (!string.IsNullOrEmpty(viewFields))
			{
				sPQuery.ViewFields = viewFields;
			}
			sPQuery.ViewAttributes = "Scope=\"Recursive\"";
			if (!string.IsNullOrEmpty(pagingInfo))
			{
				sPQuery.ListItemCollectionPosition = new SPListItemCollectionPosition(pagingInfo);
			}
			bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
			try
			{
				SPSecurity.CatchAccessDeniedException = false;
				listItemCollection = CorporateCatalog.GetItems(sPQuery);
			}
			finally
			{
				SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
			}
			if (listItemCollection.ListItemCollectionPosition != null)
			{
				result = listItemCollection.ListItemCollectionPosition.PagingInfo;
			}
		}
		return result;
	}

	internal List<SPAppMetadata> GetFeaturedApps(SPAppSubtype subtype, uint maxApp)
	{
		string queryString = null;
		if (SPAppSubtypeHelper.IsValidSubtype(subtype))
		{
			queryString = ((!SPAppSubtypeHelper.DoesIncludeAllSubtypes(subtype)) ? string.Format(CultureInfo.InvariantCulture, "<Where>\r\n                    <And>\r\n                        <And>\r\n                            <And>\r\n                                <Eq><FieldRef ID='{0}'/><Value Type='Boolean'>1</Value></Eq>\r\n                                <Eq><FieldRef ID='{1}'/><Value Type='Boolean'>1</Value></Eq>\r\n                            </And>\r\n                            <And>\r\n                                <Eq><FieldRef ID='{2}'/><Value Type='Boolean'>1</Value></Eq>\r\n                                {3}\r\n                            </And>\r\n                        </And>\r\n                        {4}\r\n                    </And>\r\n                </Where>", GuidConstants.IsFeaturedFieldID, GuidConstants.StatusFieldID, GuidConstants.IsValidAppPackageFieldID, GetSubtypeFilterExpression(subtype), GetLanguageExpression(CultureInfo.CurrentUICulture.LCID)) : string.Format(CultureInfo.InvariantCulture, "<Where>\r\n                    <And>\r\n                        <And>\r\n                            <Eq><FieldRef ID='{0}'/><Value Type='Boolean'>1</Value></Eq>\r\n                            <Eq><FieldRef ID='{1}'/><Value Type='Boolean'>1</Value></Eq>\r\n                        </And>\r\n                        <And>\r\n                            <Eq><FieldRef ID='{2}'/><Value Type='Boolean'>1</Value></Eq>\r\n                            {3}\r\n                        </And>\r\n                    </And>\r\n                </Where>", GuidConstants.IsFeaturedFieldID, GuidConstants.StatusFieldID, GuidConstants.IsValidAppPackageFieldID, GetLanguageExpression(CultureInfo.CurrentUICulture.LCID)));
		}
		else
		{
			HandleInvalidSubtype(subtype);
		}
		List<SPAppMetadata> list = new List<SPAppMetadata>();
		IEnumerable<SPCorporateCatalogAppMetadata> apps = GetApps(queryString, maxApp);
		int num = 0;
		foreach (SPCorporateCatalogAppMetadata item in RemoveDuplicateApps(apps))
		{
			list.Add(item);
			num++;
			if (num >= maxApp)
			{
				break;
			}
		}
		return list;
	}

	internal SPAppMetadataDetail GetAppDetails(string id)
	{
		Guid appID = GetAppID(id);
		SPAppMetadataDetail sPAppMetadataDetail = null;
		try
		{
			SPListItem itemByUniqueId = CorporateCatalog.GetItemByUniqueId(appID);
			sPAppMetadataDetail = new SPCorporateCatalogAppMetadataDetail(itemByUniqueId, clientWeb);
		}
		catch (ArgumentException)
		{
		}
		if (sPAppMetadataDetail == null)
		{
			sPAppMetadataDetail = GetAppDetailsByProductID(appID);
		}
		return sPAppMetadataDetail;
	}

	internal SPAppMetadataDetail GetAppDetailsByProductID(Guid productID)
	{
		Version maxVersion = null;
		List<SPListItem> list = ProcessAllListItemsWithSpecifiedProductID(productID, ViewFieldsForAppMetadataDetails, delegate(SPListItem listItem, ref List<SPListItem> resultList)
		{
			Version appVersion = GetAppVersion(listItem);
			if (appVersion != null)
			{
				if (maxVersion == null || appVersion > maxVersion)
				{
					maxVersion = appVersion;
					resultList = new List<SPListItem>();
				}
				resultList.Add(listItem);
			}
			return false;
		});
		if (list.Count == 0)
		{
			ULS.SendTraceTag(1708387u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Medium, "The SharePoint App with ID {0} does not exist in Corporate Catalog.", productID);
			throw new SPException(SPResource.GetString("CorpCuratedGalleryException_AppDetailsRemoved"));
		}
		SPListItem sPListItem = null;
		SPListItem sPListItem2 = null;
		foreach (SPListItem item in list)
		{
			string text = item[GuidConstants.MetadataLocaleFieldID] as string;
			if (!string.IsNullOrWhiteSpace(text) && int.TryParse(text, out var result) && result == CultureInfo.CurrentUICulture.LCID)
			{
				sPListItem = item;
				break;
			}
			if (sPListItem2 == null)
			{
				object obj = item[GuidConstants.IsDefaultMetadataLocaleFieldID];
				if (obj != null && (bool)obj)
				{
					sPListItem2 = item;
				}
			}
		}
		if (sPListItem != null)
		{
			return new SPCorporateCatalogAppMetadataDetail(sPListItem, clientWeb);
		}
		if (sPListItem2 != null)
		{
			return new SPCorporateCatalogAppMetadataDetail(sPListItem2, clientWeb);
		}
		return new SPCorporateCatalogAppMetadataDetail(list[0], clientWeb);
	}

	internal List<OfficeCategory> GetCategories()
	{
		List<OfficeCategory> list = new List<OfficeCategory>();
		SPFieldChoice sPFieldChoice = CorporateCatalog.Fields[GuidConstants.SPAppCategoryFieldID] as SPFieldChoice;
		OfficeCategory officeCategory = new OfficeCategory(new Dictionary<string, object>());
		officeCategory.ID = "All";
		officeCategory.Title = SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGallery_CategoryAll");
		list.Add(officeCategory);
		if (sPFieldChoice != null)
		{
			StringEnumerator enumerator = sPFieldChoice.Choices.GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					string current = enumerator.Current;
					OfficeCategory officeCategory2 = new OfficeCategory(new Dictionary<string, object>());
					officeCategory2.ID = current;
					officeCategory2.Title = current;
					list.Add(officeCategory2);
				}
			}
			finally
			{
				if (enumerator is IDisposable disposable)
				{
					disposable.Dispose();
				}
			}
		}
		return list;
	}

	internal Stream GetAppPackage(string id)
	{
		Guid appID = GetAppID(id);
		Stream result = null;
		try
		{
			SPListItem itemByUniqueId = CorporateCatalog.GetItemByUniqueId(appID);
			if (itemByUniqueId.File == null)
			{
				ULS.SendTraceTag(407650u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "The SharePoint App with list item unique ID {0} does not exist in Corporate Catalog.", appID);
				throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_AppWithSpecifiedIDNotExist", id));
			}
			if (itemByUniqueId != null)
			{
				result = itemByUniqueId.File.OpenBinaryStream();
			}
		}
		catch (ArgumentException innerEx)
		{
			ULS.SendTraceTag(407651u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "The SharePoint App with list item unique ID {0} does not exist in Corporate Catalog.", appID);
			string strMessage = SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_AppWithSpecifiedIDNotExist", id);
			throw new SPException(strMessage, innerEx);
		}
		return result;
	}

	internal Stream GetAppPackage(int listItemId)
	{
		SPListItem listItemById = GetListItemById(listItemId);
		if (listItemById == null || listItemById.File == null)
		{
			ULS.SendTraceTag(876937u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "The SharePoint App with list item Id {0} does not exist in Corporate Catalog.", listItemId);
			throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_AppWithSpecifiedIDNotExist", listItemId));
		}
		return listItemById.File.OpenBinaryStream();
	}

	internal Stream GetAppPackageByProductID(string productIdString)
	{
		string appIdWithProductID = GetAppIdWithProductID(productIdString, null);
		return GetAppPackage(appIdWithProductID);
	}

	internal Stream GetAppPackageByProductID(Guid productID, Version appVersion)
	{
		string appIdWithProductID = GetAppIdWithProductID(productID.ToString("B", CultureInfo.InvariantCulture), appVersion);
		return GetAppPackage(appIdWithProductID);
	}

	internal string GetAppIdWithProductID(string productIdString, Version appVersion)
	{
		if (!Guid.TryParse(productIdString, out var result))
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_InvalidProductID", productIdString));
		}
		Version maxVersion = null;
		string viewFieldsXml = GetViewFieldsXml(new Guid[3]
		{
			GuidConstants.VersionFieldID,
			SPBuiltInFieldId.FileLeafRef,
			SPBuiltInFieldId.UniqueId
		});
		List<SPListItem> list = ProcessAllListItemsWithSpecifiedProductID(result, viewFieldsXml, delegate(SPListItem listItem, ref List<SPListItem> resultList)
		{
			Version appVersion2 = GetAppVersion(listItem);
			if (appVersion != null)
			{
				if (appVersion2 == appVersion && listItem.File != null)
				{
					resultList.Add(listItem);
					return true;
				}
			}
			else if (maxVersion == null || maxVersion < appVersion2)
			{
				if (maxVersion != null)
				{
					resultList = new List<SPListItem>();
				}
				resultList.Add(listItem);
				maxVersion = appVersion2;
			}
			return false;
		});
		if (list.Count <= 0)
		{
			return null;
		}
		return list[0].UniqueId.ToString("B", CultureInfo.InvariantCulture);
	}

	internal Version[] GetAppVersions(Guid productID)
	{
		string viewFields = string.Format(CultureInfo.InvariantCulture, "<FieldRef Name='{0}' />", new object[1] { "AppVersion" });
		List<Version> list = ProcessAllListItemsWithSpecifiedProductID(productID, viewFields, delegate(SPListItem listItem, ref List<Version> resultList)
		{
			Version appVersion = GetAppVersion(listItem);
			if (appVersion != null && !resultList.Contains(appVersion))
			{
				resultList.Add(appVersion);
			}
			return false;
		});
		return list.ToArray();
	}

	internal static string BuildQueryForGetApps(SPAppSubtype subtype, int lcid)
	{
		string cTypeExpression = GetCTypeExpression();
		string text = string.Format(CultureInfo.InvariantCulture, "<{0}><FieldRef ID='{1}'/><Value Type='{2}'>{3}</Value></{0}>", "Eq", "{0985248F-8044-4C6F-B535-EB3AC2773D44}", "Boolean", "1");
		string validPackageExpression = GetValidPackageExpression();
		string languageExpression = GetLanguageExpression(lcid);
		string result = null;
		if (!SPAppSubtypeHelper.IsValidSubtype(subtype))
		{
			HandleInvalidSubtype(subtype);
		}
		else if (SPAppSubtypeHelper.DoesIncludeAllSubtypes(subtype))
		{
			result = string.Format(CultureInfo.InvariantCulture, "<Where><And><And><And>{0}{1}</And>{2}</And>{3}</And></Where>", cTypeExpression, text, validPackageExpression, languageExpression);
		}
		else
		{
			string subtypeFilterExpression = GetSubtypeFilterExpression(subtype);
			result = string.Format(CultureInfo.InvariantCulture, "<Where><And><And><And><And>{0}{1}</And>{2}</And>{3}</And>{4}</And></Where>", subtypeFilterExpression, cTypeExpression, text, validPackageExpression, languageExpression);
		}
		return result;
	}

	private bool TryCreateAppStateInfo(SPListItem listItem, out InternalAppStateInfo appStateInfo)
	{
		appStateInfo = null;
		if (listItem.Fields[GuidConstants.ProductIDFieldID] != null)
		{
			string text = listItem[GuidConstants.ProductIDFieldID] as string;
			if (string.IsNullOrWhiteSpace(text) || !Guid.TryParse(text, out var result))
			{
				ULS.SendTraceTag(1975779u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "Invalid product Id '{0}'", text);
				return false;
			}
			if (listItem.Fields[GuidConstants.VersionFieldID] != null)
			{
				string text2 = listItem[GuidConstants.VersionFieldID] as string;
				if (string.IsNullOrWhiteSpace(text2) || !Version.TryParse(text2, out var result2))
				{
					ULS.SendTraceTag(1975809u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "Invalid app version '{0}' for app with product Id '{0}'", text2, result);
					return false;
				}
				appStateInfo = new InternalAppStateInfo(result, webApplicationId, subscriptionId, result2, AppState.OK);
				return true;
			}
			ULS.SendTraceTag(1975810u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "Version field does not exist.");
			return false;
		}
		ULS.SendTraceTag(1975808u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "Product ID field does not exist.");
		return false;
	}

	private SPListItem GetListItemById(int listItemId, params string[] fields)
	{
		try
		{
			return CorporateCatalog.GetItemByIdSelectedFields(listItemId, fields);
		}
		catch (ArgumentException innerEx)
		{
			ULS.SendTraceTag(876938u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "The SharePoint App with list item ID {0} does not exist in Corporate Catalog.", listItemId);
			string strMessage = SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_AppWithSpecifiedIDNotExist", listItemId);
			throw new SPException(strMessage, innerEx);
		}
	}

	private static Guid GetAppID(string idString)
	{
		if (!Guid.TryParse(idString, out var result))
		{
			ULS.SendTraceTag(2097410u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "Invalid SharePoint App ID: {0}.", idString);
			throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_InvalidAppID", idString));
		}
		return result;
	}

	private static void HandleHostSiteNotExist(Exception e, bool isTenantSite)
	{
		ULS.SendTraceTag(525335u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Medium, "Corporate Catalog host site for the current {0} has been deleted.", isTenantSite ? "tenant" : "Web application");
		throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_HostSiteNotExist"), e);
	}

	private string GetQueryForSpecifiedProductID(Guid productID)
	{
		return string.Format(CultureInfo.InvariantCulture, "\r\n                <Where>\r\n                    <And>\r\n                        <Eq><FieldRef ID='{0}'/><Value Type='Guid'>{1}</Value></Eq>\r\n                        <Eq><FieldRef ID='{2}'/><Value Type='Boolean'>1</Value></Eq>\r\n                    </And>\r\n                </Where>", new object[3]
		{
			GuidConstants.ProductIDFieldID,
			productID,
			GuidConstants.StatusFieldID
		});
	}

	private static void HandleInvalidSubtype(SPAppSubtype subtype)
	{
		ULS.SendTraceTag(1647168u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Monitorable, "Invalid App subtype {0}.", subtype);
		throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_InvalidAppSubtype", subtype));
	}

	private static string GetSubtypeFilterExpression(SPAppSubtype subtype)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "<In><FieldRef ID='{0}' /><Values>", new object[1] { GuidConstants.AppSubtypeIDFieldID });
		foreach (SPAppSubtype value in Enum.GetValues(typeof(SPAppSubtype)))
		{
			if (value != SPAppSubtype.All && value != SPAppSubtype.None && (subtype & value) == value)
			{
				stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "<Value Type='Integer'>{0}</Value>", new object[1] { (int)value });
			}
		}
		stringBuilder.Append("</Values></In>");
		return stringBuilder.ToString();
	}

	private List<T> ProcessAllListItemsWithSpecifiedProductID<T>(Guid productID, string viewFields, ProcessListItem<T> filterListItem)
	{
		uint num = 30u;
		if (num > site.WebApplication.MaxItemsPerThrottledOperation)
		{
			num = site.WebApplication.MaxItemsPerThrottledOperation;
		}
		string queryForSpecifiedProductID = GetQueryForSpecifiedProductID(productID);
		SPListItemCollection listItemCollection = null;
		string text = null;
		List<T> resultList = new List<T>();
		do
		{
			text = GetListItems(queryForSpecifiedProductID, num, viewFields, text, out listItemCollection);
			foreach (SPListItem item in listItemCollection)
			{
				if (filterListItem(item, ref resultList))
				{
					return resultList;
				}
			}
		}
		while (text != null);
		return resultList;
	}

	private static Version GetAppVersion(SPListItem item)
	{
		string text = item[GuidConstants.VersionFieldID] as string;
		if (string.IsNullOrEmpty(text))
		{
			return null;
		}
		if (!Version.TryParse(text, out var result))
		{
			return null;
		}
		return result;
	}

	private static string GetViewFieldsXml(Guid[] viewFieldIds)
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (Guid guid in viewFieldIds)
		{
			stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "<FieldRef ID='{0}' />", new object[1] { guid });
		}
		return stringBuilder.ToString();
	}

	private static string GetValidPackageExpression()
	{
		return string.Format(CultureInfo.InvariantCulture, "<{0}><FieldRef ID='{1}'/><Value Type='{2}'>{3}</Value></{0}>", "Eq", "{01DF698E-7495-428C-A04F-99C8EDA6B3CD}", "Boolean", "1");
	}

	private static string GetCTypeExpression()
	{
		return string.Format(CultureInfo.InvariantCulture, "<{0}><FieldRef ID='{1}'/><Value Type='{2}'>{3}</Value></{0}>", "BeginsWith", "{03e45e84-1992-4d42-9116-26f756012634}", "Text", "0x01010C");
	}

	private static string GetLanguageExpression(int lcid)
	{
		return string.Format(CultureInfo.InvariantCulture, "<Or><Eq><FieldRef ID='{0}' /><Value Type='Text'>{1}</Value></Eq><Eq><FieldRef ID='{2}' /><Value Type='Boolean'>1</Value></Eq></Or>", new object[3]
		{
			GuidConstants.MetadataLocaleFieldID,
			lcid,
			GuidConstants.IsDefaultMetadataLocaleFieldID
		});
	}

	private static IEnumerable<SPCorporateCatalogAppMetadata> Sort(IEnumerable<SPCorporateCatalogAppMetadata> apps, CorporateCatalogSortOption sort)
	{
		IEnumerable<SPCorporateCatalogAppMetadata> enumerable = null;
		return sort switch
		{
			CorporateCatalogSortOption.ByTitleAscending => apps.OrderBy((SPCorporateCatalogAppMetadata appMetadata) => appMetadata.Title, StringComparer.Create(CultureInfo.CurrentCulture, ignoreCase: true)), 
			CorporateCatalogSortOption.ByDateDescending => apps.OrderByDescending((SPCorporateCatalogAppMetadata appMetadata) => appMetadata.License.AppearanceDate), 
			_ => apps, 
		};
	}

	private static IEnumerable<SPCorporateCatalogAppMetadata> RemoveDuplicateApps(IEnumerable<SPCorporateCatalogAppMetadata> apps)
	{
		IEnumerable<SPCorporateCatalogAppMetadata> enumerable = apps.OrderBy((SPCorporateCatalogAppMetadata appMetadata) => new AppMetadataKey
		{
			ProductId = appMetadata.ProductId,
			Version = appMetadata.Version,
			IsDefaultAppMetadataLocale = appMetadata.IsDefaultLanguage
		}, new AppMetadataKeyComparer());
		List<SPCorporateCatalogAppMetadata> list = new List<SPCorporateCatalogAppMetadata>();
		Guid guid = Guid.Empty;
		string a = null;
		foreach (SPCorporateCatalogAppMetadata item in enumerable)
		{
			if (guid != item.ProductId || !string.Equals(a, item.Version))
			{
				list.Add(item);
				guid = item.ProductId;
				a = item.Version;
			}
		}
		return list;
	}

	private static bool ContainsString(string str1, string str2)
	{
		if (str1 != null && str1.IndexOf(str2, StringComparison.CurrentCultureIgnoreCase) >= 0)
		{
			return true;
		}
		return false;
	}
}
