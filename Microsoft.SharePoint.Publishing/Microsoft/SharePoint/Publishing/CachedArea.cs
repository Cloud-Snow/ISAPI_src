using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing;

internal class CachedArea : CachedObject, ICachedArea, ICachedObject, IDisposable, ICacheAble
{
	private class CLQData
	{
		public int estimatedSize;

		public bool isError;

		public bool isPartial;

		public Exception exception;

		public List<string> orderByColumnHeaders;

		public List<SPFieldType> orderByColumnTypes;

		public List<bool> orderByColumnAsc;

		public DataTable superReaderRows;

		public DataTable superUserRows;

		public List<string> columnsToRemove;

		public DateTime siteLastModifiedTime;

		public DateTime timeCached;

		public List<string> majorIdsInSuperUserTable;

		public CLQData()
		{
			orderByColumnHeaders = new List<string>();
			checked
			{
				estimatedSize += 40;
				orderByColumnTypes = new List<SPFieldType>();
				estimatedSize += 40;
				orderByColumnAsc = new List<bool>();
				estimatedSize += 40;
				columnsToRemove = new List<string>();
				estimatedSize += 40;
				majorIdsInSuperUserTable = new List<string>();
				estimatedSize += 40;
				estimatedSize += CachedObjectUtils.EstimateSize(estimatedSize);
				estimatedSize += CachedObjectUtils.EstimateSize(isError);
				estimatedSize += CachedObjectUtils.EstimateSize(isPartial);
				estimatedSize += CachedObjectUtils.EstimateSize(siteLastModifiedTime);
				estimatedSize += CachedObjectUtils.EstimateSize(timeCached);
			}
		}
	}

	private delegate void RetryAble(PublishingWeb area);

	private enum ObjectVisibility
	{
		Both,
		SuperReader,
		SuperUser
	}

	private bool isArea;

	protected string defaultPageUrl;

	protected Hashtable webProperties;

	protected string publicSiteUrl;

	protected int anonymousPageCacheProfileId;

	protected int authenticatedPageCacheProfileId;

	protected bool inheritGlobalNavigation;

	protected bool inheritCurrentNavigation;

	protected bool navigationShowSiblings;

	protected bool globalNavigationIncludeSubSites;

	protected bool globalNavigationIncludePages;

	protected bool currentNavigationIncludeSubSites;

	protected bool currentNavigationIncludePages;

	protected int globalNavigationDynamicChildLimit;

	protected int currentNavigationDynamicChildLimit;

	protected OrderingMethod navigationOrderingMethod;

	protected AutomaticSortingMethod navigationAutomaticSortingMethod;

	protected bool navigationSortAscending;

	internal Dictionary<Guid, bool> globalNavigationExcludes;

	internal Dictionary<Guid, bool> currentNavigationExcludes;

	protected object crossListQueryLockObject = new object();

	protected Guid pagesListId;

	protected string pagesListName;

	protected int collationLCID;

	private string variationGroupId;

	private int variationLocaleLcid;

	private int languageLcid;

	private int localeLcid;

	private string locale;

	protected string[] childWebNames;

	private string webTemplate;

	private Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, ICachedList> childLists;

	private long childListsSize;

	private Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, ICachedList> childListsByUrl;

	private long childListsByUrlSize;

	private Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, ICachedList> childListsByGuid;

	private long childListsByGuidSize;

	private Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, StringCollection[]> childIdsForQuery;

	private Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, CLQData> childRowsForCrossListQuery;

	private Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, CachedCatalogInfo> catalogSettingsCache;

	private List<string> catalogQueryProperties;

	private Dictionary<Guid, AddinSettings> siteServicesAddinsSettingsCache;

	internal bool invalidateDependencies = true;

	private bool isDirty;

	public Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, CachedCatalogInfo> CatalogSettingsCache => catalogSettingsCache;

	public List<string> CatalogQueryProperties => catalogQueryProperties;

	public Dictionary<Guid, AddinSettings> SiteServicesAddinsSettingsCache => siteServicesAddinsSettingsCache;

	public bool IsDirty
	{
		get
		{
			return isDirty;
		}
		set
		{
			if (!isDirty)
			{
				isDirty = value;
			}
		}
	}

	public override string Audience
	{
		get
		{
			string result = null;
			if (IsArea && !string.IsNullOrEmpty(DefaultPageUrl))
			{
				ICachedPage cachedPage = factory.CreatePageFromUrl(CommonUtilities.ConcatUrls(base.Url, DefaultPageUrl), null, base.WebId);
				result = ((cachedPage == null) ? string.Empty : cachedPage.Audience);
			}
			return result;
		}
	}

	public bool IsArea => isArea;

	public bool IsMarkedAsInVariationSourceHierarchy
	{
		get
		{
			if (!webProperties.ContainsKey("__InSourceHierarchy"))
			{
				return false;
			}
			object obj = webProperties["__InSourceHierarchy"];
			if (obj != null)
			{
				return Convert.ToBoolean(obj, CultureInfo.InvariantCulture);
			}
			return false;
		}
	}

	public bool GlobalNavigationIncludeSubSites => globalNavigationIncludeSubSites;

	public bool GlobalNavigationIncludePages => globalNavigationIncludePages;

	public bool CurrentNavigationIncludeSubSites => currentNavigationIncludeSubSites;

	public bool CurrentNavigationIncludePages => currentNavigationIncludePages;

	public override bool IncludeInGlobalNavigation
	{
		get
		{
			if (parentId != null && factory.CreateWebFromUrl(parentId) is CachedArea cachedArea && cachedArea.globalNavigationExcludes.ContainsKey(uniqueId))
			{
				return !cachedArea.globalNavigationExcludes[uniqueId];
			}
			return true;
		}
	}

	public override bool IncludeInCurrentNavigation
	{
		get
		{
			if (parentId != null && factory.CreateWebFromUrl(parentId) is CachedArea cachedArea && cachedArea.currentNavigationExcludes.ContainsKey(uniqueId))
			{
				return !cachedArea.currentNavigationExcludes[uniqueId];
			}
			return true;
		}
	}

	public OrderingMethod NavigationOrderingMethod => navigationOrderingMethod;

	public AutomaticSortingMethod NavigationAutomaticSortingMethod => navigationAutomaticSortingMethod;

	public bool NavigationSortAscending => navigationSortAscending;

	public bool InheritGlobalNavigation => inheritGlobalNavigation;

	public bool InheritCurrentNavigation => inheritCurrentNavigation;

	public bool NavigationShowSiblings => navigationShowSiblings;

	public int GlobalNavigationDynamicChildLimit => globalNavigationDynamicChildLimit;

	public int CurrentNavigationDynamicChildLimit => currentNavigationDynamicChildLimit;

	public int AnonymousPageCacheProfileId => anonymousPageCacheProfileId;

	public int AuthenticatedPageCacheProfileId => authenticatedPageCacheProfileId;

	public Guid PagesListId => pagesListId;

	public string DefaultPageUrl => defaultPageUrl;

	public int CollationLCID => collationLCID;

	public string VariationGroupId => variationGroupId;

	public int VariationLocaleLcid => variationLocaleLcid;

	public int LanguageLcid => languageLcid;

	public int LocaleLcid => localeLcid;

	public string Locale => locale;

	public string[] ChildWebNames => childWebNames;

	public string WebTemplate => webTemplate;

	public Hashtable Properties => webProperties;

	public string PublicSiteUrl => publicSiteUrl;

	public string PagesListName => pagesListName;

	public static CachedArea CreateCachedArea(PublishingWeb area, ICachedObjectFactory factory, string parentId)
	{
		if (area.IsRoot)
		{
			parentId = null;
		}
		else if (parentId == null)
		{
			SPWeb sPWeb = null;
			try
			{
				sPWeb = factory.OpenWebFromSuperUserSite(area.Web.ParentWebId);
				parentId = CachedAreaUtils.GetAreaId(sPWeb);
			}
			finally
			{
				if (sPWeb != null)
				{
					CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
					CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPWeb.Site);
				}
			}
		}
		CachedUserResource cachedUserResource = new CachedUserResource(area.Web.TitleResource, area.Web.UICulture, area.Web.ServerRelativeUrl);
		CachedUserResource cachedUserResource2 = new CachedUserResource(area.Web.DescriptionResource, area.Web.UICulture, "");
		return new CachedArea(area, CachedAreaUtils.GetAreaId(area.Web), parentId, cachedUserResource, area.Web.ServerRelativeUrl, cachedUserResource2, factory);
	}

	private CachedArea(PublishingWeb area, string id, string parentId, CachedUserResource title, string url, CachedUserResource description, ICachedObjectFactory factory)
		: base(factory, area.Web, NodeTypes.Area, id, parentId, title, url, description)
	{
		uniqueId = area.Web.ID;
		scopeId = area.Web.RoleAssignments.Id;
		createdDate = area.CreatedDate;
		lastModifiedDate = area.LastModifiedDate;
		childLists = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, ICachedList>();
		AdjustEstimatedSize(250L, updateCacheTotal: false);
		childListsByUrl = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, ICachedList>();
		AdjustEstimatedSize(250L, updateCacheTotal: false);
		childListsByGuid = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, ICachedList>();
		AdjustEstimatedSize(250L, updateCacheTotal: false);
		childIdsForQuery = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, StringCollection[]>();
		AdjustEstimatedSize(250L, updateCacheTotal: false);
		childRowsForCrossListQuery = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, CLQData>();
		AdjustEstimatedSize(250L, updateCacheTotal: false);
		isArea = PublishingWeb.ReturnIsPublishingWebProperty(area.Web);
		AdjustEstimatedSize(isArea);
		webProperties = new Hashtable(area.Web.AllProperties);
		AdjustEstimatedSize(50L, updateCacheTotal: false);
		publicSiteUrl = SeoSettings.GetPublicSiteUrl(area.Web.Site);
		AdjustEstimatedSize(publicSiteUrl);
		foreach (DictionaryEntry allProperty in area.Web.AllProperties)
		{
			AdjustEstimatedSize(allProperty.Value as string);
		}
		checked
		{
			AdjustEstimatedSize(webProperties.Count * 30, updateCacheTotal: false);
			catalogSettingsCache = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, CachedCatalogInfo>();
			AdjustEstimatedSize(250L, updateCacheTotal: false);
			PopulatedCatalogSettings(area.Web.Url);
			if (catalogQueryProperties != null)
			{
				foreach (string catalogQueryProperty in catalogQueryProperties)
				{
					AdjustEstimatedSize(catalogQueryProperty);
				}
			}
			siteServicesAddinsSettingsCache = new Dictionary<Guid, AddinSettings>();
			AdjustEstimatedSize(250L, updateCacheTotal: false);
			LoadSiteServicesAddinsSettings(area.Web.Url);
			collationLCID = (int)area.Web.RegionalSettings.CollationLCID;
			AdjustEstimatedSize(collationLCID);
			languageLcid = (int)area.Web.Language;
			AdjustEstimatedSize(languageLcid);
			localeLcid = area.Web.Locale.LCID;
			AdjustEstimatedSize(localeLcid);
			locale = area.Web.Locale.Name;
			AdjustEstimatedSize(locale);
			anonymousPageCacheProfileId = area.AnonymousPageCacheProfileId;
			AdjustEstimatedSize(anonymousPageCacheProfileId);
			authenticatedPageCacheProfileId = area.AuthenticatedPageCacheProfileId;
			AdjustEstimatedSize(authenticatedPageCacheProfileId);
			globalNavigationIncludeSubSites = area.Navigation.GlobalIncludeSubSites;
			AdjustEstimatedSize(globalNavigationIncludeSubSites);
			globalNavigationIncludePages = area.Navigation.GlobalIncludePages;
			AdjustEstimatedSize(globalNavigationIncludePages);
			currentNavigationIncludeSubSites = area.Navigation.CurrentIncludeSubSites;
			AdjustEstimatedSize(currentNavigationIncludeSubSites);
			currentNavigationIncludePages = area.Navigation.CurrentIncludePages;
			AdjustEstimatedSize(currentNavigationIncludePages);
			navigationOrderingMethod = area.Navigation.OrderingMethod;
			AdjustEstimatedSize(navigationOrderingMethod);
			navigationAutomaticSortingMethod = area.Navigation.AutomaticSortingMethod;
			AdjustEstimatedSize(navigationAutomaticSortingMethod);
			navigationSortAscending = area.Navigation.SortAscending;
			AdjustEstimatedSize(navigationSortAscending);
			inheritGlobalNavigation = area.Navigation.InheritGlobal;
			AdjustEstimatedSize(inheritGlobalNavigation);
			inheritCurrentNavigation = area.Navigation.InheritCurrent;
			AdjustEstimatedSize(inheritCurrentNavigation);
			navigationShowSiblings = area.Navigation.ShowSiblings;
			AdjustEstimatedSize(navigationShowSiblings);
			globalNavigationDynamicChildLimit = area.Navigation.GlobalDynamicChildLimit;
			AdjustEstimatedSize(globalNavigationDynamicChildLimit);
			currentNavigationDynamicChildLimit = area.Navigation.CurrentDynamicChildLimit;
			AdjustEstimatedSize(currentNavigationDynamicChildLimit);
			Dictionary<Guid, bool> dictionary = area.Navigation.GlobalNavigationExcludes;
			globalNavigationExcludes = new Dictionary<Guid, bool>(dictionary.Count);
			AdjustEstimatedSize(50L, updateCacheTotal: false);
			foreach (KeyValuePair<Guid, bool> item in dictionary)
			{
				globalNavigationExcludes[item.Key] = item.Value;
				AdjustEstimatedSize(item.Key);
				AdjustEstimatedSize(item.Value);
			}
			AdjustEstimatedSize(globalNavigationExcludes.Count * 30, updateCacheTotal: false);
			dictionary = area.Navigation.CurrentNavigationExcludes;
			currentNavigationExcludes = new Dictionary<Guid, bool>(dictionary.Count);
			AdjustEstimatedSize(50L, updateCacheTotal: false);
			foreach (KeyValuePair<Guid, bool> item2 in dictionary)
			{
				currentNavigationExcludes[item2.Key] = item2.Value;
				AdjustEstimatedSize(item2.Key);
				AdjustEstimatedSize(item2.Value);
			}
			AdjustEstimatedSize(currentNavigationExcludes.Count * 30, updateCacheTotal: false);
			variationGroupId = area.VariationGroupId;
			AdjustEstimatedSize(variationGroupId);
			variationLocaleLcid = -1;
			VariationLabel label = area.Label;
			if (label != null && int.TryParse(label.Locale, out var result))
			{
				variationLocaleLcid = result;
			}
			AdjustEstimatedSize(variationLocaleLcid);
			pagesListId = area.PagesListId;
			AdjustEstimatedSize(pagesListId);
			pagesListName = area.PagesListName;
			AdjustEstimatedSize(pagesListName);
			RetryAble retryAble = delegate(PublishingWeb areaForAction)
			{
				defaultPageUrl = areaForAction.DefaultPageUrl;
				childWebNames = areaForAction.Web.Webs.Names.ToArray();
				string[] array = childWebNames;
				foreach (string value in array)
				{
					AdjustEstimatedSize(value);
				}
				webTemplate = areaForAction.Web.WebTemplate;
				AdjustEstimatedSize(webTemplate);
			};
			bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
			area.Web.Site.CatchAccessDeniedException = false;
			try
			{
				retryAble(area);
			}
			catch (UnauthorizedAccessException)
			{
				SPSite superReaderSite = factory.SuperReaderSite;
				SPWeb superReaderIdentityWeb = GetSuperReaderIdentityWeb(superReaderSite);
				PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(superReaderIdentityWeb);
				if (base.ObjectFactory.CacheManager.AclCache is AclCache aclCache)
				{
					aclCache.AddAclIfNecessary(scopeId, publishingWeb.Web);
				}
				try
				{
					retryAble(publishingWeb);
				}
				catch (InvalidPublishingWebException)
				{
					if (isArea)
					{
						ULS.SendTraceTag(6369553u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "Unable to get Area DefaultPageUrl.");
					}
				}
				finally
				{
					CachedObjectFactoryUtils.DisposeOfWebIfNecessary(superReaderIdentityWeb);
					CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(superReaderSite);
				}
			}
			catch (InvalidPublishingWebException)
			{
				if (IsArea)
				{
					ULS.SendTraceTag(6369554u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "Unable to get DefaultPageUrl.");
				}
			}
			finally
			{
				SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
			}
			AdjustEstimatedSize(defaultPageUrl);
			if (area.Web.DoesUserHavePermissions(SPBasePermissions.EnumeratePermissions))
			{
				if (base.ObjectFactory.CacheManager.AclCache is AclCache aclCache2)
				{
					aclCache2.AddAclIfNecessary(scopeId, area.Web);
				}
			}
			else
			{
				if (base.ObjectFactory.CacheManager.AclCache.GetAclForScope(scopeId) != null)
				{
					return;
				}
				SPSite superReaderSite2 = factory.SuperReaderSite;
				SPWeb sPWeb = null;
				try
				{
					sPWeb = GetSuperReaderIdentityWeb(superReaderSite2);
					if (base.ObjectFactory.CacheManager.AclCache is AclCache aclCache3)
					{
						aclCache3.AddAclIfNecessary(scopeId, sPWeb);
					}
				}
				finally
				{
					CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
					CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(superReaderSite2);
				}
			}
		}
	}

	public ICachedArea CreateRefreshedVersion(out List<ICachedObjectWrapper> newObjects)
	{
		newObjects = new List<ICachedObjectWrapper>();
		if (IsDirty)
		{
			return null;
		}
		if (base.CacheVersion != factory.FlushCount)
		{
			return null;
		}
		IsDirty = true;
		CachedArea cachedArea = null;
		SPWeb sPWeb = null;
		SPSite superUserSite = factory.SuperUserSite;
		try
		{
			sPWeb = GetIdentityWeb(base.UniqueId, superUserSite, isSuperUser: true);
			if (sPWeb != null)
			{
				SiteCacheSettings siteCacheSettings = SiteCacheSettings.GetSiteCacheSettings(superUserSite);
				cachedArea = CreateCachedArea(PublishingWeb.GetPublishingWeb(sPWeb), factory, parentId);
				cachedArea.CacheVersion = base.CacheVersion;
				ArrayList arrayList = new ArrayList(childRowsForCrossListQuery.Keys);
				foreach (object item in arrayList)
				{
					string text = item as string;
					if (!childRowsForCrossListQuery.TryGetValue(text, out var value) || (siteCacheSettings.CbqFlushOnTimeChange && value.timeCached.AddSeconds(siteCacheSettings.CbqTimeToLive) < DateTime.Now))
					{
						if (string.IsNullOrEmpty(text))
						{
							continue;
						}
						bool result = false;
						string[] array = text.Split(new string[1] { "|" }, StringSplitOptions.None);
						if (array.Length == 8)
						{
							if (string.Equals(superUserSite.Zone.ToString(), array[5], StringComparison.OrdinalIgnoreCase))
							{
								SPSiteDataQuery sPSiteDataQuery = new SPSiteDataQuery();
								sPSiteDataQuery.Query = array[0];
								sPSiteDataQuery.Webs = array[1];
								sPSiteDataQuery.ViewFields = array[2];
								sPSiteDataQuery.Lists = array[3];
								sPSiteDataQuery.RowLimit = uint.Parse(array[4], CultureInfo.InvariantCulture);
								int localLcid = int.Parse(array[6], CultureInfo.InvariantCulture);
								bool.TryParse(array[7], out result);
								cachedArea.GetCrossListQuery(sPSiteDataQuery, sPWeb, onlyPopulateCache: true, result, localLcid);
							}
						}
						else
						{
							ULS.SendTraceTag(6369555u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "invalid format for cross list query key found in CreateRefreshedVersion.");
						}
					}
					else
					{
						cachedArea.childRowsForCrossListQuery[text] = value;
						cachedArea.AdjustEstimatedSize(value.estimatedSize, updateCacheTotal: false);
						cachedArea.AdjustEstimatedSize(35L, updateCacheTotal: true);
					}
				}
				foreach (KeyValuePair<PortalSiteMapProvider, PortalSiteMapNode> item2 in siteMapNodeCache)
				{
					if (item2.Value is PortalWebSiteMapNode portalWebSiteMapNode && (portalWebSiteMapNode.FetchedWebs || portalWebSiteMapNode.FetchedPages) && cachedArea.GetNavigationNode(item2.Key) is PortalWebSiteMapNode portalWebSiteMapNode2)
					{
						NodeTypes includedTypes = (NodeTypes)((portalWebSiteMapNode.FetchedWebs ? 1 : 0) | (portalWebSiteMapNode.FetchedPages ? 2 : 0));
						portalWebSiteMapNode2.PopulateNavigationChildren(includedTypes);
					}
				}
				if (childIdsForQuery != null)
				{
					foreach (object key4 in childIdsForQuery.Keys)
					{
						if (key4 is string text2)
						{
							string[] array2 = text2.Split(new string[1] { "|" }, StringSplitOptions.None);
							if (array2.Length == 3)
							{
								SPQuery sPQuery = new SPQuery();
								sPQuery.Query = array2[1];
								sPQuery.RowLimit = uint.Parse(array2[2], CultureInfo.InvariantCulture);
								cachedArea.GetChildForListByQuery(array2[0], sPQuery, sPWeb, onlyPopulateCache: true, ref newObjects);
							}
							else
							{
								ULS.SendTraceTag(6369556u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "invalid format for list query key found in CreateRefreshedVersion.");
							}
						}
					}
				}
				if (childLists != null)
				{
					cachedArea.childLists = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, ICachedList>();
					foreach (string key5 in childLists.Keys)
					{
						cachedArea.childLists[key5] = childLists[key5];
					}
					cachedArea.AdjustEstimatedSize(childListsSize);
				}
				if (childListsByGuid != null)
				{
					cachedArea.childListsByGuid = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, ICachedList>();
					foreach (string key6 in childListsByGuid.Keys)
					{
						cachedArea.childListsByGuid[key6] = childListsByGuid[key6];
					}
					cachedArea.AdjustEstimatedSize(childListsByGuidSize);
				}
				if (childListsByUrl != null)
				{
					cachedArea.childListsByUrl = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, ICachedList>();
					foreach (string key7 in childListsByUrl.Keys)
					{
						cachedArea.childListsByUrl[key7] = childListsByUrl[key7];
					}
					cachedArea.AdjustEstimatedSize(childListsByUrlSize);
				}
			}
		}
		finally
		{
			CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
			CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(superUserSite);
		}
		return cachedArea;
	}

	public void SetParent(ICachedArea parentArea)
	{
	}

	public override PortalSiteMapNode CreateSiteMapNode(PortalSiteMapProvider provider, PortalWebSiteMapNode webNode)
	{
		return new PortalWebSiteMapNode(provider, this);
	}

	private static void NormalizeQuery(SPSiteDataQuery query, CLQData cachedResult)
	{
		XmlDocument xmlDocument = new XmlDocument();
		xmlDocument.LoadXml("<root>" + query.ViewFields + "</root>");
		string text = query.ViewFields;
		bool flag = false;
		if (xmlDocument.SelectSingleNode("root/FieldRef[@Name='ScopeId']") == null)
		{
			text += "<FieldRef Name=\"ScopeId\" />";
			flag = true;
			cachedResult.columnsToRemove.Add("ScopeId");
		}
		if (xmlDocument.SelectSingleNode("root/FieldRef[@Name='_Level']") == null)
		{
			text += "<FieldRef Name=\"_Level\" />";
			flag = true;
			cachedResult.columnsToRemove.Add("_Level");
		}
		if (xmlDocument.SelectSingleNode("root/FieldRef[@Name='UniqueId']") == null)
		{
			text += "<FieldRef Name=\"UniqueId\" />";
			flag = true;
			cachedResult.columnsToRemove.Add("UniqueId");
		}
		if (xmlDocument.SelectSingleNode("root/ListProperty[@Name='DraftVersionVisibility']") == null)
		{
			text += "<ListProperty Name=\"DraftVersionVisibility\" />";
			flag = true;
			cachedResult.columnsToRemove.Add("ListProperty.DraftVersionVisibility");
		}
		checked
		{
			if (query.Query.Contains("OrderBy"))
			{
				XmlDocument xmlDocument2 = new XmlDocument();
				xmlDocument2.LoadXml("<root>" + query.Query + "</root>");
				if (xmlDocument2.SelectSingleNode("root/OrderBy") is XmlElement xmlElement)
				{
					foreach (XmlNode childNode in xmlElement.ChildNodes)
					{
						if (childNode.Attributes["Ascending"] != null)
						{
							cachedResult.orderByColumnAsc.Add(bool.Parse(childNode.Attributes["Ascending"].Value));
						}
						else
						{
							cachedResult.orderByColumnAsc.Add(item: true);
						}
						cachedResult.estimatedSize += CachedObjectUtils.EstimateSize(true);
						cachedResult.estimatedSize += 10;
						if (childNode.Name == "FieldRef")
						{
							if (childNode.Attributes["Name"] != null)
							{
								string value = childNode.Attributes["Name"].Value;
								if (xmlDocument.SelectSingleNode("root/FieldRef[@Name='" + value + "']") == null)
								{
									text = text + "<FieldRef Name=\"" + value + "\" />";
									cachedResult.columnsToRemove.Add(value);
									flag = true;
								}
								cachedResult.orderByColumnHeaders.Add(value);
								cachedResult.estimatedSize += CachedObjectUtils.EstimateSize(value);
								cachedResult.estimatedSize += 10;
							}
							else if (childNode.Attributes["ID"] != null)
							{
								string value2 = childNode.Attributes["ID"].Value;
								if (xmlDocument.SelectSingleNode("root/FieldRef[@ID='" + value2 + "']") == null)
								{
									text = text + "<FieldRef ID=\"" + value2 + "\" />";
									cachedResult.columnsToRemove.Add(value2);
									flag = true;
								}
								cachedResult.orderByColumnHeaders.Add(value2);
								cachedResult.estimatedSize += CachedObjectUtils.EstimateSize(value2);
								cachedResult.estimatedSize += 10;
							}
						}
						else if (childNode.Name == "ListProperty")
						{
							string value3 = childNode.Attributes["Name"].Value;
							if (xmlDocument.SelectSingleNode("root/ListProperty[@Name='" + value3 + "']") == null)
							{
								text = text + "<ListProperty Name=\"" + value3 + "\" />";
								cachedResult.columnsToRemove.Add("ListProperty." + value3);
								flag = true;
							}
							cachedResult.orderByColumnHeaders.Add("ListProperty." + value3);
							cachedResult.estimatedSize += CachedObjectUtils.EstimateSize(value3);
							cachedResult.estimatedSize += 10;
						}
						else if (childNode.Name == "ProjectProperty")
						{
							string value4 = childNode.Attributes["Name"].Value;
							if (xmlDocument.SelectSingleNode("root/ProjectProperty[@Name='" + value4 + "']") == null)
							{
								text = text + "<ProjectProperty Name=\"" + value4 + "\" />";
								cachedResult.columnsToRemove.Add("ProjectProperty." + value4);
								flag = true;
							}
							cachedResult.orderByColumnHeaders.Add("ProjectProperty." + value4);
							cachedResult.estimatedSize += CachedObjectUtils.EstimateSize(value4);
							cachedResult.estimatedSize += 10;
						}
					}
				}
			}
			else
			{
				cachedResult.orderByColumnHeaders.Add("ID");
				cachedResult.orderByColumnAsc.Add(item: true);
				cachedResult.estimatedSize += CachedObjectUtils.EstimateSize("ID") + CachedObjectUtils.EstimateSize(true);
				cachedResult.estimatedSize += 20;
			}
			if (flag)
			{
				query.ViewFields = text;
			}
		}
	}

	private static void GetFieldSortInformation(DataTable resultSet, CLQData cachedResultSet, SPWeb elevatedWeb)
	{
		string text = elevatedWeb.ID.ToString();
		bool flag = false;
		bool flag2 = false;
		foreach (string orderByColumnHeader in cachedResultSet.orderByColumnHeaders)
		{
			if (!orderByColumnHeader.StartsWith("ListProperty.", StringComparison.OrdinalIgnoreCase) && !orderByColumnHeader.StartsWith("ProjectProperty.", StringComparison.OrdinalIgnoreCase))
			{
				flag2 = true;
				break;
			}
		}
		checked
		{
			if (!flag2)
			{
				for (int i = 0; i < cachedResultSet.orderByColumnHeaders.Count; i++)
				{
					cachedResultSet.orderByColumnTypes.Add(SPFieldType.Text);
					cachedResultSet.estimatedSize += CachedObjectUtils.EstimateSize(SPFieldType.Text);
					cachedResultSet.estimatedSize += 10;
				}
				return;
			}
			foreach (DataRow row in resultSet.Rows)
			{
				if (!(row["WebId"] as string == text))
				{
					continue;
				}
				flag = true;
				SPList sPList = elevatedWeb.Lists[new Guid(row["ListId"] as string)];
				foreach (string orderByColumnHeader2 in cachedResultSet.orderByColumnHeaders)
				{
					if (orderByColumnHeader2.StartsWith("ListProperty.", StringComparison.OrdinalIgnoreCase) || orderByColumnHeader2.StartsWith("ProjectProperty.", StringComparison.OrdinalIgnoreCase))
					{
						cachedResultSet.orderByColumnTypes.Add(SPFieldType.Text);
						cachedResultSet.estimatedSize += CachedObjectUtils.EstimateSize(SPFieldType.Text);
						cachedResultSet.estimatedSize += 10;
						continue;
					}
					Guid result;
					if (sPList.Fields.ContainsField(orderByColumnHeader2))
					{
						cachedResultSet.orderByColumnTypes.Add(sPList.Fields.GetField(orderByColumnHeader2).Type);
					}
					else if (Guid.TryParse(orderByColumnHeader2, out result))
					{
						cachedResultSet.orderByColumnTypes.Add(sPList.Fields[result].Type);
					}
					else
					{
						ULS.SendTraceTag(6369557u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "Couldn't find column{0} to sort by.", orderByColumnHeader2);
					}
					cachedResultSet.estimatedSize += CachedObjectUtils.EstimateSize(SPFieldType.Text);
					cachedResultSet.estimatedSize += 10;
				}
				break;
			}
			if (flag)
			{
				return;
			}
			SPWeb sPWeb = null;
			try
			{
				bool isSiteAdmin = elevatedWeb.CurrentUser.IsSiteAdmin;
				sPWeb = GetIdentityWeb(new Guid(resultSet.Rows[0]["WebId"] as string), elevatedWeb.Site, isSiteAdmin);
				SPList sPList2 = sPWeb.Lists[new Guid(resultSet.Rows[0]["ListId"] as string)];
				foreach (string orderByColumnHeader3 in cachedResultSet.orderByColumnHeaders)
				{
					if (orderByColumnHeader3.StartsWith("ListProperty.", StringComparison.OrdinalIgnoreCase) || orderByColumnHeader3.StartsWith("ProjectProperty.", StringComparison.OrdinalIgnoreCase))
					{
						cachedResultSet.orderByColumnTypes.Add(SPFieldType.Text);
						cachedResultSet.estimatedSize += CachedObjectUtils.EstimateSize(SPFieldType.Text);
						cachedResultSet.estimatedSize += 10;
						continue;
					}
					if (sPList2.Fields.ContainsField(orderByColumnHeader3))
					{
						cachedResultSet.orderByColumnTypes.Add(sPList2.Fields.GetField(orderByColumnHeader3).Type);
					}
					else
					{
						cachedResultSet.orderByColumnTypes.Add(sPList2.Fields[new Guid(orderByColumnHeader3)].Type);
					}
					cachedResultSet.estimatedSize += CachedObjectUtils.EstimateSize(SPFieldType.Text);
					cachedResultSet.estimatedSize += 10;
				}
			}
			finally
			{
				CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
			}
		}
	}

	public DataTable GetCrossListQuery(SPSiteDataQuery query, SPWeb currentContext, bool onlyPopulateCache, bool useSpQueryOnList, int localLcid = 0)
	{
		return GetCrossListQueryResults(query, currentContext, onlyPopulateCache, useSpQueryOnList, localLcid)?.Data;
	}

	public SiteDataResults GetCrossListQueryResults(SPSiteDataQuery query, SPWeb currentContext, bool onlyPopulateCache, bool useSpQueryOnList, int localLcid)
	{
		SiteCacheSettings siteCacheSettings = SiteCacheSettings.GetSiteCacheSettings(currentContext.Site);
		CLQData value = null;
		DataTable dataTable = null;
		DataTable dataTable2 = null;
		CultureInfo cultureInfo = null;
		if (localLcid == 0)
		{
			localLcid = CultureInfo.CurrentUICulture.LCID;
		}
		else
		{
			cultureInfo = CultureInfo.CurrentUICulture;
			Thread.CurrentThread.CurrentUICulture = new CultureInfo(localLcid);
		}
		checked
		{
			try
			{
				string key = query.Query + "|" + query.Webs + "|" + query.ViewFields + "|" + query.Lists + "|" + query.RowLimit.ToString(CultureInfo.InvariantCulture) + "|" + currentContext.Site.Zone.ToString() + "|" + localLcid.ToString(CultureInfo.InvariantCulture) + "|" + useSpQueryOnList;
				if (!childRowsForCrossListQuery.TryGetValue(key, out value) || (siteCacheSettings.CbqFlushOnSiteChange && value.siteLastModifiedTime != currentContext.Site.LastContentModifiedDate) || (siteCacheSettings.CbqFlushOnTimeChange && value.timeCached.AddSeconds(siteCacheSettings.CbqTimeToLive) < DateTime.Now) || (value.isError && value.timeCached.AddSeconds(10.0) < DateTime.Now))
				{
					lock (crossListQueryLockObject)
					{
						if (!childRowsForCrossListQuery.TryGetValue(key, out value) || (siteCacheSettings.CbqFlushOnSiteChange && value.siteLastModifiedTime != currentContext.Site.LastContentModifiedDate) || (siteCacheSettings.CbqFlushOnTimeChange && value.timeCached.AddSeconds(siteCacheSettings.CbqTimeToLive) < DateTime.Now) || (value.isError && value.timeCached.AddSeconds(10.0) < DateTime.Now))
						{
							value = new CLQData();
							value.siteLastModifiedTime = currentContext.Site.LastContentModifiedDate;
							value.timeCached = DateTime.Now;
							NormalizeQuery(query, value);
							SPSite site = null;
							SPSite site2 = null;
							SPWeb sPWeb = null;
							SPWeb sPWeb2 = null;
							try
							{
								site = factory.SuperUserSite;
								site2 = factory.SuperReaderSite;
								sPWeb = GetSuperUserIdentityWeb(site);
								sPWeb2 = GetSuperReaderIdentityWeb(site2);
								uint rowLimit = query.RowLimit;
								if (query.RowLimit != 0)
								{
									if (query.RowLimit < unchecked(uint.MaxValue / siteCacheSettings.CbqMultiplier))
									{
										query.RowLimit *= (uint)siteCacheSettings.CbqMultiplier;
									}
									else
									{
										query.RowLimit = uint.MaxValue;
									}
								}
								SiteDataResults siteData = CachedAreaUtils.GetSiteData(sPWeb2, query, useSpQueryOnList);
								SiteDataResults siteData2 = CachedAreaUtils.GetSiteData(sPWeb, query, useSpQueryOnList);
								value.isPartial = siteData.Partial || siteData2.Partial;
								dataTable2 = siteData2.Data;
								dataTable = siteData.Data;
								query.RowLimit = rowLimit;
								if (dataTable2.Rows.Count > 0)
								{
									GetFieldSortInformation(dataTable2, value, sPWeb);
								}
								else if (dataTable.Rows.Count > 0)
								{
									GetFieldSortInformation(dataTable, value, sPWeb2);
								}
								List<DataRow> list = new List<DataRow>();
								foreach (DataRow row in dataTable2.Rows)
								{
									if (int.Parse(row["_Level"] as string, CultureInfo.InvariantCulture) == 1)
									{
										list.Add(row);
										string text = row["UniqueId"] as string;
										value.majorIdsInSuperUserTable.Add(text);
										value.estimatedSize += CachedObjectUtils.EstimateSize(text);
										continue;
									}
									value.estimatedSize += 40;
									object[] itemArray = row.ItemArray;
									foreach (object value2 in itemArray)
									{
										value.estimatedSize += 10 + CachedObjectUtils.EstimateSize(value2);
									}
								}
								value.majorIdsInSuperUserTable.Sort();
								foreach (DataRow item in list)
								{
									item.Delete();
								}
								foreach (DataRow row2 in dataTable.Rows)
								{
									value.estimatedSize += 40;
									object[] itemArray2 = row2.ItemArray;
									foreach (object value3 in itemArray2)
									{
										value.estimatedSize += 10 + CachedObjectUtils.EstimateSize(value3);
									}
								}
								foreach (DataRow row3 in dataTable.Rows)
								{
									value.estimatedSize += 40;
									object[] itemArray3 = row3.ItemArray;
									foreach (object value4 in itemArray3)
									{
										value.estimatedSize += 10 + CachedObjectUtils.EstimateSize(value4);
									}
								}
								value.superUserRows = dataTable2;
								value.superReaderRows = dataTable;
								if (childRowsForCrossListQuery.ContainsKey(key))
								{
									AdjustEstimatedSize(-childRowsForCrossListQuery[key].estimatedSize, updateCacheTotal: false);
								}
								childRowsForCrossListQuery[key] = value;
								AdjustEstimatedSize(value.estimatedSize, updateCacheTotal: false);
								AdjustEstimatedSize(35L, updateCacheTotal: true);
							}
							catch (Exception exception)
							{
								value.isError = true;
								value.exception = exception;
								childRowsForCrossListQuery[key] = value;
								throw;
							}
							finally
							{
								CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
								CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb2);
								CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(site);
								CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(site2);
							}
						}
					}
				}
				if (onlyPopulateCache)
				{
					return null;
				}
				if (value.isError)
				{
					throw value.exception;
				}
				DataTable value5 = MergeDataTablesforCrossListQuery(value, currentContext, query.RowLimit);
				return new SiteDataResults(value5, value.isPartial);
			}
			finally
			{
				if (cultureInfo != null)
				{
					Thread.CurrentThread.CurrentUICulture = cultureInfo;
				}
			}
		}
	}

	private DataTable MergeDataTablesforCrossListQuery(CLQData cachedResult, SPWeb currentContext, uint rowLimit)
	{
		DataTable superUserRows = cachedResult.superUserRows;
		DataTable superReaderRows = cachedResult.superReaderRows;
		DataTable dataTable = new DataTable();
		dataTable.Locale = superUserRows.Locale;
		if (superUserRows.Rows.Count > 0)
		{
			foreach (DataColumn column in superUserRows.Columns)
			{
				dataTable.Columns.Add(column.ColumnName, column.DataType, column.Expression);
			}
			dataTable.Locale = superUserRows.Locale;
		}
		else
		{
			if (superReaderRows.Rows.Count <= 0)
			{
				return dataTable;
			}
			foreach (DataColumn column2 in superReaderRows.Columns)
			{
				dataTable.Columns.Add(column2.ColumnName, column2.DataType, column2.Expression);
			}
			dataTable.Locale = superReaderRows.Locale;
		}
		bool flag = false;
		Dictionary<string, DataRow> dictionary = null;
		if (superUserRows.Rows.Count > 0 && superReaderRows.Rows.Count > 0)
		{
			dictionary = new Dictionary<string, DataRow>();
			flag = true;
		}
		int num = 0;
		int num2 = 0;
		checked
		{
			while ((num < superUserRows.Rows.Count || num2 < superReaderRows.Rows.Count) && dataTable.Rows.Count < rowLimit)
			{
				if (num == superUserRows.Rows.Count)
				{
					DataRow dataRow = superReaderRows.Rows[num2++];
					if (!flag)
					{
						if (UserCanSeeRow(dataRow, currentContext, cachedResult.majorIdsInSuperUserTable))
						{
							dataTable.Rows.Add(dataRow.ItemArray);
						}
					}
					else if (!dictionary.ContainsKey(dataRow["UniqueId"] as string) && UserCanSeeRow(dataRow, currentContext, cachedResult.majorIdsInSuperUserTable))
					{
						dataTable.Rows.Add(dataRow.ItemArray);
					}
					continue;
				}
				if (num2 == superReaderRows.Rows.Count)
				{
					DataRow dataRow2 = superUserRows.Rows[num++];
					if (!flag)
					{
						if (UserCanSeeRow(dataRow2, currentContext, cachedResult.majorIdsInSuperUserTable))
						{
							dataTable.Rows.Add(dataRow2.ItemArray);
						}
						continue;
					}
					DataRow value = null;
					if (!dictionary.TryGetValue(dataRow2["UniqueId"] as string, out value))
					{
						if (UserCanSeeRow(dataRow2, currentContext, cachedResult.majorIdsInSuperUserTable))
						{
							dataTable.Rows.Add(dataRow2.ItemArray);
						}
					}
					else if (UserCanSeeRow(dataRow2, currentContext, cachedResult.majorIdsInSuperUserTable))
					{
						value.Delete();
						dataTable.Rows.Add(dataRow2.ItemArray);
					}
					continue;
				}
				DataRow dataRow3 = superUserRows.Rows[num];
				DataRow dataRow4 = superReaderRows.Rows[num2];
				if (SuperUserRowIsFirst(dataRow3, dataRow4, cachedResult))
				{
					if (UserCanSeeRow(dataRow3, currentContext, cachedResult.majorIdsInSuperUserTable))
					{
						DataRow value2 = null;
						bool flag2 = false;
						if (dictionary.TryGetValue(dataRow3["UniqueID"] as string, out value2))
						{
							value2.Delete();
						}
						else
						{
							flag2 = true;
						}
						dataTable.Rows.Add(dataRow3.ItemArray);
						if (flag2)
						{
							dictionary.Add(dataRow3["UniqueID"] as string, dataTable.Rows[dataTable.Rows.Count - 1]);
						}
					}
					num++;
				}
				else
				{
					if (UserCanSeeRow(dataRow4, currentContext, cachedResult.majorIdsInSuperUserTable) && !dictionary.ContainsKey(dataRow4["UniqueID"] as string))
					{
						dataTable.Rows.Add(dataRow4.ItemArray);
						dictionary.Add(dataRow4["UniqueID"] as string, dataTable.Rows[dataTable.Rows.Count - 1]);
					}
					num2++;
				}
			}
			foreach (string item in cachedResult.columnsToRemove)
			{
				dataTable.Columns.Remove(item);
			}
			return dataTable;
		}
	}

	private static int NormalizeIntCell(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return 0;
		}
		return int.Parse(value, CultureInfo.InvariantCulture);
	}

	private static bool NormalizeBoolCell(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return false;
		}
		return bool.Parse(value);
	}

	private static double NormalizeDoubleCell(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return 0.0;
		}
		return double.Parse(value, CultureInfo.InvariantCulture);
	}

	private static DateTime NormalizeDateCell(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return DateTime.MinValue;
		}
		return DateTime.Parse(value, CultureInfo.InvariantCulture);
	}

	private static int CompareCell(string superUserCell, string superReaderCell, SPFieldType fieldType)
	{
		int result = 0;
		try
		{
			switch (fieldType)
			{
			case SPFieldType.Integer:
			case SPFieldType.Counter:
			{
				int num3 = NormalizeIntCell(superUserCell);
				int num4 = NormalizeIntCell(superReaderCell);
				if (num3 < num4)
				{
					result = -1;
					break;
				}
				if (num3 == num4)
				{
					result = 0;
					break;
				}
				return 1;
			}
			case SPFieldType.Number:
			case SPFieldType.Currency:
			{
				double num = NormalizeDoubleCell(superUserCell);
				double num2 = NormalizeDoubleCell(superReaderCell);
				result = ((!(num < num2)) ? ((num != num2) ? 1 : 0) : (-1));
				break;
			}
			case SPFieldType.Boolean:
			case SPFieldType.Attachments:
			case SPFieldType.Recurrence:
			case SPFieldType.CrossProjectLink:
			case SPFieldType.AllDayEvent:
			{
				bool flag = NormalizeBoolCell(superUserCell);
				bool flag2 = NormalizeBoolCell(superReaderCell);
				result = ((flag != flag2) ? ((!flag) ? 1 : (-1)) : 0);
				break;
			}
			case SPFieldType.DateTime:
			{
				DateTime t = NormalizeDateCell(superUserCell);
				DateTime t2 = NormalizeDateCell(superReaderCell);
				result = DateTime.Compare(t, t2);
				break;
			}
			default:
				result = string.Compare(superUserCell, superReaderCell, StringComparison.OrdinalIgnoreCase);
				break;
			}
		}
		catch (FormatException)
		{
			ULS.SendTraceTag(6369558u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "Could not parse content for cells.  SuperUserCell = {0}, SuperReaderCell = {1}, contenttype = {2}.", superUserCell, superReaderCell, fieldType.ToString());
		}
		return result;
	}

	private static bool SuperUserRowIsFirst(DataRow superUserRow, DataRow superReaderRow, CLQData cacheResult)
	{
		checked
		{
			for (int i = 0; i < cacheResult.orderByColumnHeaders.Count; i++)
			{
				string columnName = cacheResult.orderByColumnHeaders[i];
				bool flag = cacheResult.orderByColumnAsc[i];
				SPFieldType fieldType = cacheResult.orderByColumnTypes[i];
				string text = superUserRow[columnName] as string;
				string text2 = superReaderRow[columnName] as string;
				if (text != null && text2 != null && text.Contains(";#"))
				{
					text = text.Substring(text.IndexOf(";#", StringComparison.OrdinalIgnoreCase) + 2);
					text2 = text2.Substring(text2.IndexOf(";#", StringComparison.OrdinalIgnoreCase) + 2);
				}
				int num = CompareCell(text, text2, fieldType);
				if (num != 0)
				{
					if (num < 0)
					{
						return flag;
					}
					return !flag;
				}
			}
			return true;
		}
	}

	private static SPBasePermissions PermissionToViewDraft(DraftVisibilityType draftVisibility)
	{
		SPBasePermissions result = SPBasePermissions.ViewListItems;
		switch (draftVisibility)
		{
		case DraftVisibilityType.Approver:
			result = SPBasePermissions.ApproveItems;
			break;
		case DraftVisibilityType.Author:
			result = SPBasePermissions.EditListItems;
			break;
		case DraftVisibilityType.Reader:
			result = SPBasePermissions.ViewListItems;
			break;
		}
		return result;
	}

	private bool UserCanSeeRow(DataRow row, SPWeb currentContext, List<string> majorIdsInSuperUserTable)
	{
		ICacheManager cacheManager = base.ObjectFactory.CacheManager;
		string text = row["ScopeId"] as string;
		int num = text.IndexOf(";", StringComparison.OrdinalIgnoreCase);
		if (num >= 0)
		{
			text = text.Substring(checked(num + 2));
		}
		try
		{
			Guid key = new Guid(text);
			SPReusableAcl sPReusableAcl = cacheManager.AclCache.GetAclForScope(key);
			if (sPReusableAcl == null)
			{
				SPSite superUserSite = factory.SuperUserSite;
				try
				{
					sPReusableAcl = superUserSite.GetReusableAclForScope(key);
				}
				finally
				{
					CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(superUserSite);
				}
				cacheManager.AclCache[key] = sPReusableAcl;
			}
			if (sPReusableAcl != null)
			{
				SPBasePermissions effectiveRightsForAcl = currentContext.Site.GetEffectiveRightsForAcl(sPReusableAcl, currentContext);
				DraftVisibilityType draftVisibility = (DraftVisibilityType)int.Parse(row["ListProperty.DraftVersionVisibility"] as string, CultureInfo.InvariantCulture);
				SPFileLevel sPFileLevel = (SPFileLevel)checked((byte)int.Parse(row["_Level"] as string, CultureInfo.InvariantCulture));
				SPBasePermissions sPBasePermissions = SPBasePermissions.ViewListItems;
				SPBasePermissions sPBasePermissions2 = SPBasePermissions.ApproveItems;
				sPBasePermissions2 = PermissionToViewDraft(draftVisibility);
				if (sPFileLevel != SPFileLevel.Published)
				{
					sPBasePermissions = sPBasePermissions2;
				}
				if (sPBasePermissions != sPBasePermissions2 && (effectiveRightsForAcl & sPBasePermissions2) == sPBasePermissions2 && majorIdsInSuperUserTable.BinarySearch(row["UniqueId"] as string) < 0)
				{
					return false;
				}
				return (effectiveRightsForAcl & sPBasePermissions) == sPBasePermissions;
			}
		}
		catch (FormatException)
		{
		}
		catch (OverflowException)
		{
		}
		catch (ArgumentNullException)
		{
		}
		return true;
	}

	private static string BuildQueryDictionaryKey(string listName, SPQuery query)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(listName.ToUpperInvariant());
		stringBuilder.Append("|");
		stringBuilder.Append(query.Query);
		stringBuilder.Append("|");
		stringBuilder.Append(query.RowLimit.ToString(CultureInfo.InvariantCulture));
		if (!string.IsNullOrEmpty(query.ViewAttributes))
		{
			stringBuilder.Append("|");
			stringBuilder.Append(query.ViewAttributes);
		}
		if (query.Folder != null && !string.IsNullOrEmpty(query.Folder.ServerRelativeUrl))
		{
			stringBuilder.Append("|");
			stringBuilder.Append(query.Folder.ServerRelativeUrl);
		}
		return stringBuilder.ToString();
	}

	public List<ICachedListItem> GetChildForListByQuery(string listName, SPQuery query, SPWeb contextWeb, bool onlyPopulateCache, ref List<ICachedObjectWrapper> itemsFetched, bool skipIfThrottled = false)
	{
		List<ICachedListItem> result = new List<ICachedListItem>();
		StringCollection[] value = null;
		StringCollection superReaderIDs = null;
		StringCollection superUserIDs = null;
		bool flag = true;
		Dictionary<string, CachedObjectWrapper> dictionary = new Dictionary<string, CachedObjectWrapper>();
		string text = BuildQueryDictionaryKey(listName, query);
		if (childIdsForQuery.TryGetValue(text, out value))
		{
			ULS.SendTraceTag(6369559u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Cache Hit for query Web - {0}, ListName - {1}, Query - {2}.", base.Url, listName, query.Query);
			superReaderIDs = value[0];
			superUserIDs = value[1];
			if (superUserIDs != null)
			{
				StringEnumerator enumerator = superUserIDs.GetEnumerator();
				try
				{
					while (enumerator.MoveNext())
					{
						string current = enumerator.Current;
						if (!(factory.TryCreateListItemWrapperFromUrl(current) is CachedObjectWrapper cachedObjectWrapper))
						{
							flag = false;
							break;
						}
						dictionary[cachedObjectWrapper.ID] = cachedObjectWrapper;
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
			if (superReaderIDs != null && flag)
			{
				StringEnumerator enumerator2 = superReaderIDs.GetEnumerator();
				try
				{
					while (enumerator2.MoveNext())
					{
						string current2 = enumerator2.Current;
						if (!(factory.TryCreateListItemWrapperFromUrl(current2) is CachedObjectWrapper cachedObjectWrapper2))
						{
							flag = false;
							break;
						}
						dictionary[cachedObjectWrapper2.ID] = cachedObjectWrapper2;
					}
				}
				finally
				{
					if (enumerator2 is IDisposable disposable2)
					{
						disposable2.Dispose();
					}
				}
			}
		}
		else
		{
			flag = false;
		}
		if (!flag)
		{
			ULS.SendTraceTag(6369560u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Cache miss for query Web (nor all entries not found) - {0}, ListName - {1}, Query - {2}.", base.Url, listName, query.Query);
			value = new StringCollection[2];
			dictionary.Clear();
			using (new SPMonitoredScope("CachedArea: Caching SPQuery against against list: " + listName + ", web: " + base.ID, 50u, new SPSqlQueryCounter()))
			{
				SPSite superUserSite = factory.SuperUserSite;
				SPSite superReaderSite = factory.SuperReaderSite;
				SPWeb superUserIdentityWeb = GetSuperUserIdentityWeb(superUserSite);
				SPWeb sPWeb = null;
				Guid empty = Guid.Empty;
				try
				{
					superUserIDs = new StringCollection();
					superReaderIDs = new StringCollection();
					SPList sPList = superUserIdentityWeb.Lists[listName];
					if (sPList != null && (!skipIfThrottled || !sPList.IsThrottled))
					{
						empty = sPList.ID;
						checked
						{
							if (query.RowLimit != 0 && query.RowLimit < 200)
							{
								if (query.RowLimit < 66)
								{
									query.RowLimit *= 3u;
								}
								else
								{
									query.RowLimit = 200u;
								}
							}
							ULS.SendTraceTag(6369561u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Fetching {0} items.", query.RowLimit);
							uint countItemsToFetch = 0u;
							uint countItemsFetched = 0u;
							if (query.RowLimit != 0 && query.RowLimit < uint.MaxValue)
							{
								countItemsToFetch = query.RowLimit;
								if (query.RowLimit > 200)
								{
									if (query.RowLimit > 200)
									{
										ULS.SendTraceTag(6369562u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.High, "The caller is requesting '{0}' items which is more than the limit of '{0}'.", query.RowLimit, 200u);
									}
									query.RowLimit = 200u;
								}
							}
							else
							{
								query.RowLimit = 200u;
							}
							Dictionary<Guid, SPListItem> superUserItemMap = new Dictionary<Guid, SPListItem>();
							Dictionary<Guid, SPListItem> superReaderItemMap = new Dictionary<Guid, SPListItem>();
							bool enableMinorVersions = sPList.EnableMinorVersions;
							ContentIterator ci = new ContentIterator();
							ULS.SendTraceTag(6369564u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Fetching super user items.");
							enableMinorVersions = true;
							ci.ProcessListItems(sPList, query, delegate(SPListItem superUserItem)
							{
								superUserItemMap[superUserItem.UniqueId] = superUserItem;
								superUserIDs.Add(CachedListItemUtils.GetItemId(superUserItem));
								countItemsFetched++;
								if (countItemsToFetch != 0 && countItemsFetched >= countItemsToFetch)
								{
									ci.Cancel = true;
								}
							}, (SPListItem item, Exception e) => true);
							if (enableMinorVersions)
							{
								ULS.SendTraceTag(6369565u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Fetching SuperReader items.");
								countItemsFetched = 0u;
								sPWeb = GetSuperReaderIdentityWeb(superReaderSite);
								SPList list = sPWeb.Lists[empty];
								ContentIterator readerIterator = new ContentIterator();
								query.ListItemCollectionPosition = null;
								readerIterator.ProcessListItems(list, query, delegate(SPListItem superReaderListItem)
								{
									superReaderItemMap[superReaderListItem.UniqueId] = superReaderListItem;
									superReaderIDs.Add(CachedListItemUtils.GetItemId(superReaderListItem));
									countItemsFetched++;
									if (countItemsToFetch != 0 && countItemsFetched >= countItemsToFetch)
									{
										readerIterator.Cancel = true;
									}
								}, (SPListItem item, Exception e) => true);
							}
							else
							{
								StringEnumerator enumerator3 = superUserIDs.GetEnumerator();
								try
								{
									while (enumerator3.MoveNext())
									{
										string current3 = enumerator3.Current;
										superReaderIDs.Add(current3);
									}
								}
								finally
								{
									if (enumerator3 is IDisposable disposable3)
									{
										disposable3.Dispose();
									}
								}
							}
							List<FieldMetaData> fieldInfo = null;
							foreach (Guid key in superUserItemMap.Keys)
							{
								SPListItem value2 = null;
								superUserItemMap.TryGetValue(key, out value2);
								SPListItem value3 = null;
								superReaderItemMap.TryGetValue(key, out value3);
								CachedObjectWrapper cachedObjectWrapper3 = factory.CreateWrappedObject(value2, value3, ref fieldInfo);
								if (cachedObjectWrapper3 != null)
								{
									dictionary[cachedObjectWrapper3.ID] = cachedObjectWrapper3;
									if (onlyPopulateCache)
									{
										itemsFetched.Add(cachedObjectWrapper3);
									}
								}
							}
							if (enableMinorVersions)
							{
								foreach (Guid key2 in superReaderItemMap.Keys)
								{
									if (!superUserItemMap.ContainsKey(key2))
									{
										CachedObjectWrapper cachedObjectWrapper4 = factory.CreateWrappedObject(null, superReaderItemMap[key2], ref fieldInfo);
										if (onlyPopulateCache)
										{
											itemsFetched.Add(cachedObjectWrapper4);
										}
										dictionary[cachedObjectWrapper4.ID] = cachedObjectWrapper4;
									}
								}
							}
							ULS.SendTraceTag(6369566u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Merging super user and super reader items.");
							value[0] = superReaderIDs;
							value[1] = superUserIDs;
						}
						if (query.RowLimit != 0 && query.RowLimit < uint.MaxValue)
						{
							query.RowLimit /= 3u;
						}
					}
				}
				catch (ArgumentOutOfRangeException)
				{
				}
				catch (ArgumentException)
				{
				}
				finally
				{
					CachedObjectFactoryUtils.DisposeOfWebIfNecessary(superUserIdentityWeb);
					CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
					CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(superUserSite);
					CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(superReaderSite);
				}
			}
			childIdsForQuery[text] = value;
			AdjustEstimatedSize(text);
			if (onlyPopulateCache)
			{
				return null;
			}
			if (value != null)
			{
				AdjustEstimatedSize(40L, updateCacheTotal: false);
				StringCollection[] array = value;
				foreach (StringCollection stringCollection in array)
				{
					if (stringCollection != null)
					{
						AdjustEstimatedSize(40L, updateCacheTotal: false);
						StringEnumerator enumerator6 = stringCollection.GetEnumerator();
						try
						{
							while (enumerator6.MoveNext())
							{
								string current6 = enumerator6.Current;
								AdjustEstimatedSize(current6);
								AdjustEstimatedSize(10);
							}
						}
						finally
						{
							if (enumerator6 is IDisposable disposable4)
							{
								disposable4.Dispose();
							}
						}
					}
					AdjustEstimatedSize(10);
				}
			}
			AdjustEstimatedSize(35L, updateCacheTotal: true);
		}
		ULS.SendTraceTag(6369567u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Creating result set.");
		StringCollection stringCollection2 = new StringCollection();
		if (superUserIDs != null)
		{
			ULS.SendTraceTag(6369568u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Adding super user IDs.");
			StringEnumerator enumerator7 = superUserIDs.GetEnumerator();
			try
			{
				while (enumerator7.MoveNext())
				{
					string current7 = enumerator7.Current;
					stringCollection2.Add(current7);
				}
			}
			finally
			{
				if (enumerator7 is IDisposable disposable5)
				{
					disposable5.Dispose();
				}
			}
		}
		StringCollection stringCollection3 = new StringCollection();
		if (superReaderIDs != null)
		{
			ULS.SendTraceTag(6369569u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Adding Super Reader IDs.");
			StringEnumerator enumerator8 = superReaderIDs.GetEnumerator();
			try
			{
				while (enumerator8.MoveNext())
				{
					string current8 = enumerator8.Current;
					stringCollection3.Add(current8);
				}
			}
			finally
			{
				if (enumerator8 is IDisposable disposable6)
				{
					disposable6.Dispose();
				}
			}
		}
		if (stringCollection3 == null || stringCollection3.Count == 0)
		{
			ULS.SendTraceTag(6369570u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Nothing from SuperReaders.");
			if (stringCollection2 != null)
			{
				result = CreateResultSetFromSuperUser(stringCollection2, dictionary, contextWeb, query);
			}
		}
		else if (stringCollection2 == null || stringCollection2.Count == 0)
		{
			ULS.SendTraceTag(6369571u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Nothing from SuperUsers.");
			if (stringCollection3 != null)
			{
				result = CreateResultSetFromSuperReader(stringCollection3, dictionary, contextWeb, query);
			}
		}
		else
		{
			ULS.SendTraceTag(6369600u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Content from SuperReaders and SuperUsers.  Merging.");
			XmlDocument xmlDocument = new XmlDocument();
			xmlDocument.LoadXml("<root>" + query.Query + "</root>");
			XmlElement xmlElement = xmlDocument.SelectSingleNode("root/OrderBy") as XmlElement;
			List<XmlElement> list2 = new List<XmlElement>();
			if (xmlElement != null)
			{
				foreach (XmlNode childNode in xmlElement.ChildNodes)
				{
					list2.Add(childNode as XmlElement);
				}
			}
			result = CreateResultSetFromSuperUserAndSuperReader(stringCollection3, stringCollection2, dictionary, contextWeb, query, list2, base.ObjectFactory);
		}
		return result;
	}

	private static bool IsLessThan(object lhs, object rhs)
	{
		if (rhs == null)
		{
			return false;
		}
		if (lhs == null)
		{
			return true;
		}
		string text = lhs as string;
		string text2 = rhs as string;
		if (text != null && text2 != null)
		{
			return string.Compare(text, text2, StringComparison.OrdinalIgnoreCase) < 0;
		}
		if (lhs is DateTime && rhs is DateTime)
		{
			return (DateTime)lhs < (DateTime)rhs;
		}
		if (lhs is int && rhs is int)
		{
			return (int)lhs < (int)rhs;
		}
		if (lhs is Guid && rhs is Guid)
		{
			return string.Compare(lhs.ToString(), rhs.ToString(), StringComparison.OrdinalIgnoreCase) < 0;
		}
		if (lhs is bool && rhs is bool)
		{
			if ((bool)lhs)
			{
				return true;
			}
			return false;
		}
		if (lhs is int && rhs is int)
		{
			return (int)lhs < (int)rhs;
		}
		if (lhs is double && rhs is double)
		{
			return (double)lhs < (double)rhs;
		}
		throw new InvalidOperationException();
	}

	private static bool IsBefore(ICachedListItem lhs, ICachedListItem rhs, List<XmlElement> fieldRefs)
	{
		if (fieldRefs.Count > 0)
		{
			foreach (XmlElement fieldRef in fieldRefs)
			{
				if (fieldRef.Attributes["Name"] != null)
				{
					string value = fieldRef.Attributes["Name"].Value;
					bool flag = true;
					if (fieldRef.Attributes["Ascending"] != null)
					{
						flag = bool.Parse(fieldRef.Attributes["Ascending"].Value);
					}
					if (IsLessThan(lhs[value], rhs[value]))
					{
						return flag;
					}
					if (!IsLessThan(lhs[value], rhs[value]))
					{
						return !flag;
					}
					continue;
				}
				throw new InvalidOperationException();
			}
			return true;
		}
		return lhs.ListItemId < rhs.ListItemId;
	}

	private static bool UserCanSee(CachedObjectWrapper wrapper, SPWeb contextWeb, ObjectVisibility visibility, out ICachedListItem correctItem)
	{
		correctItem = null;
		if (wrapper.MajorVersion == null && visibility != ObjectVisibility.SuperReader)
		{
			if (wrapper.MinorVersion is CachedListItem cachedListItem && cachedListItem.UserHasRights(contextWeb, cachedListItem.DraftViewRightsRequired))
			{
				correctItem = wrapper.MinorVersion;
				return true;
			}
			return false;
		}
		if (wrapper.MinorVersion == null && visibility != ObjectVisibility.SuperUser)
		{
			if (wrapper.MajorVersion.UserHasRights(contextWeb, SPBasePermissions.ViewListItems))
			{
				correctItem = wrapper.MajorVersion as ICachedListItem;
				return true;
			}
			return false;
		}
		switch (visibility)
		{
		case ObjectVisibility.SuperUser:
			if (wrapper.MinorVersion is CachedListItem cachedListItem4 && cachedListItem4.UserHasRights(contextWeb, cachedListItem4.DraftViewRightsRequired))
			{
				correctItem = wrapper.MinorVersion;
				return true;
			}
			return false;
		case ObjectVisibility.SuperReader:
			if (wrapper.MinorVersion is CachedListItem cachedListItem3 && cachedListItem3.UserHasRights(contextWeb, cachedListItem3.DraftViewRightsRequired))
			{
				return false;
			}
			if (wrapper.MajorVersion != null && wrapper.MajorVersion.UserHasRights(contextWeb, SPBasePermissions.ViewListItems))
			{
				correctItem = wrapper.MajorVersion as ICachedListItem;
				return true;
			}
			return false;
		default:
			if (wrapper.MinorVersion is CachedListItem cachedListItem2 && cachedListItem2.UserHasRights(contextWeb, cachedListItem2.DraftViewRightsRequired))
			{
				correctItem = wrapper.MinorVersion;
				return true;
			}
			if (wrapper.MajorVersion.UserHasRights(contextWeb, SPBasePermissions.ViewListItems))
			{
				correctItem = wrapper.MajorVersion as ICachedListItem;
				return true;
			}
			return false;
		}
	}

	private static List<ICachedListItem> CreateResultSetFromSuperUserAndSuperReader(StringCollection superReaderItemIDs, StringCollection superUserItemIDs, Dictionary<string, CachedObjectWrapper> cachedObjects, SPWeb contextWeb, SPQuery query, List<XmlElement> fieldrefs, ICachedObjectFactory objectFactory)
	{
		int num = 0;
		uint num2 = query.RowLimit;
		if (num2 == 0)
		{
			num2 = uint.MaxValue;
		}
		List<ICachedListItem> list = new List<ICachedListItem>();
		int num3 = 0;
		int num4 = 0;
		StringCollection stringCollection = new StringCollection();
		StringCollection stringCollection2 = new StringCollection();
		StringEnumerator enumerator = superUserItemIDs.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				CachedObjectWrapper value = null;
				cachedObjects.TryGetValue(current, out value);
				if (value == null || (contextWeb.CurrentUser.UserToken != objectFactory.SuperUserSite.UserToken && !UserCanSee(value, contextWeb, ObjectVisibility.SuperUser, out var _)))
				{
					stringCollection.Add(current);
				}
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		StringEnumerator enumerator2 = superReaderItemIDs.GetEnumerator();
		try
		{
			while (enumerator2.MoveNext())
			{
				string current2 = enumerator2.Current;
				if (!UserCanSee(cachedObjects[current2], contextWeb, ObjectVisibility.SuperReader, out var _))
				{
					stringCollection2.Add(current2);
				}
			}
		}
		finally
		{
			if (enumerator2 is IDisposable disposable2)
			{
				disposable2.Dispose();
			}
		}
		StringEnumerator enumerator3 = stringCollection.GetEnumerator();
		try
		{
			while (enumerator3.MoveNext())
			{
				string current3 = enumerator3.Current;
				superUserItemIDs.Remove(current3);
			}
		}
		finally
		{
			if (enumerator3 is IDisposable disposable3)
			{
				disposable3.Dispose();
			}
		}
		StringEnumerator enumerator4 = stringCollection2.GetEnumerator();
		try
		{
			while (enumerator4.MoveNext())
			{
				string current4 = enumerator4.Current;
				superReaderItemIDs.Remove(current4);
			}
		}
		finally
		{
			if (enumerator4 is IDisposable disposable4)
			{
				disposable4.Dispose();
			}
		}
		checked
		{
			while (num < num2 && (num3 < superReaderItemIDs.Count || num4 < superUserItemIDs.Count))
			{
				if (num3 == superReaderItemIDs.Count)
				{
					ICachedListItem correctItem3 = null;
					if (UserCanSee(cachedObjects[superUserItemIDs[num4]], contextWeb, ObjectVisibility.Both, out correctItem3))
					{
						list.Add(correctItem3);
					}
					num4++;
					continue;
				}
				if (num4 == superUserItemIDs.Count)
				{
					ICachedListItem correctItem4 = null;
					if (UserCanSee(cachedObjects[superReaderItemIDs[num3]], contextWeb, ObjectVisibility.SuperReader, out correctItem4))
					{
						list.Add(correctItem4);
					}
					num3++;
					continue;
				}
				ICachedListItem correctItem5 = null;
				ICachedListItem correctItem6 = null;
				if (UserCanSee(cachedObjects[superReaderItemIDs[num3]], contextWeb, ObjectVisibility.SuperReader, out correctItem5))
				{
					if (UserCanSee(cachedObjects[superUserItemIDs[num4]], contextWeb, ObjectVisibility.SuperUser, out correctItem6))
					{
						if (IsBefore(correctItem5, correctItem6, fieldrefs))
						{
							superUserItemIDs.Remove(correctItem5.ID);
							list.Add(correctItem5);
							num3++;
						}
						else
						{
							superReaderItemIDs.Remove(correctItem6.ID);
							list.Add(correctItem6);
							num4++;
						}
					}
					else
					{
						num4++;
					}
				}
				else
				{
					num3++;
				}
			}
			return list;
		}
	}

	private static List<ICachedListItem> CreateResultSetFromSuperReader(StringCollection superReaderItemIDs, Dictionary<string, CachedObjectWrapper> superReaderCachedObjects, SPWeb contextWeb, SPQuery query)
	{
		int num = 0;
		List<ICachedListItem> list = new List<ICachedListItem>();
		StringEnumerator enumerator = superReaderItemIDs.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				if (!superReaderCachedObjects.TryGetValue(current, out var value))
				{
					continue;
				}
				CachedListItem cachedListItem = value.MinorVersion as CachedListItem;
				CachedListItem cachedListItem2 = value.MajorVersion as CachedListItem;
				if (((cachedListItem2 != null && cachedListItem2.UserHasRights(contextWeb)) || (cachedListItem != null && cachedListItem.UserHasRights(contextWeb, cachedListItem.DraftViewRightsRequired))) && (cachedListItem == null || !cachedListItem.UserHasRights(contextWeb, cachedListItem.DraftViewRightsRequired) || (cachedListItem2 == null && cachedListItem.UserHasRights(contextWeb, cachedListItem.DraftViewRightsRequired))))
				{
					if (cachedListItem2 != null)
					{
						list.Add(cachedListItem2);
					}
					else
					{
						list.Add(cachedListItem);
					}
					num = checked(num + 1);
					if (query.RowLimit != 0 && num == query.RowLimit)
					{
						break;
					}
				}
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		return list;
	}

	private static List<ICachedListItem> CreateResultSetFromSuperUser(StringCollection superUserItemIDs, Dictionary<string, CachedObjectWrapper> superUserCachedObjects, SPWeb contextWeb, SPQuery query)
	{
		int num = 0;
		List<ICachedListItem> list = new List<ICachedListItem>();
		if (superUserItemIDs != null)
		{
			StringEnumerator enumerator = superUserItemIDs.GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					string current = enumerator.Current;
					if (superUserCachedObjects.TryGetValue(current, out var value) && value != null && value.GetCorrectVersionForUser(contextWeb) is ICachedListItem cachedListItem && cachedListItem.UserHasRights(contextWeb, SPBasePermissions.ViewListItems))
					{
						list.Add(cachedListItem);
						num = checked(num + 1);
						if (query.RowLimit != 0 && num == query.RowLimit)
						{
							break;
						}
					}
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

	public ICachedList GetChildListByUrl(string listurl)
	{
		ICachedList value = null;
		checked
		{
			if (!childListsByUrl.TryGetValue(listurl, out value))
			{
				SPSite superReaderSite = factory.SuperReaderSite;
				SPWeb superReaderIdentityWeb = GetSuperReaderIdentityWeb(superReaderSite);
				try
				{
					SPList list = superReaderIdentityWeb.GetList(CommonUtilities.ConcatUrls(superReaderIdentityWeb.Url, listurl));
					if (list != null)
					{
						value = new CachedList(list, factory);
					}
				}
				catch (ArgumentOutOfRangeException)
				{
					ULS.SendTraceTag(6369601u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Unable to get List with URL {0} from web {1}.", listurl, base.Url);
				}
				catch (FileNotFoundException)
				{
					ULS.SendTraceTag(6369602u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Unable to get List with URL {0} from web {1}.", listurl, base.Url);
				}
				catch (ArgumentException)
				{
					ULS.SendTraceTag(6369603u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Unable to get List with URL {0} from web {1}.", listurl, base.Url);
				}
				finally
				{
					CachedObjectFactoryUtils.DisposeOfWebIfNecessary(superReaderIdentityWeb);
					CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(superReaderSite);
				}
				childListsByUrl[listurl] = value;
				childListsByUrlSize += CachedObjectUtils.EstimateSize(listurl);
				AdjustEstimatedSize(listurl);
				if (value != null)
				{
					AdjustEstimatedSize(value.EstimatedSize, updateCacheTotal: false);
					childListsByUrlSize += value.EstimatedSize;
				}
				AdjustEstimatedSize(35L, updateCacheTotal: true);
				childListsByUrlSize += 35L;
			}
			return value;
		}
	}

	public ICachedList GetChildListByGuid(Guid listIdGuid)
	{
		ICachedList value = null;
		string text = listIdGuid.ToString();
		checked
		{
			if (!childListsByGuid.TryGetValue(text.ToString(), out value))
			{
				using (new SPMonitoredScope("Load ICachedList:" + text, 10u, new SPSqlQueryCounter()))
				{
					SPSite superReaderSite = factory.SuperReaderSite;
					SPWeb superReaderIdentityWeb = GetSuperReaderIdentityWeb(superReaderSite);
					try
					{
						SPList list = null;
						CommonUtilities.TryGetListByID(superReaderIdentityWeb, listIdGuid, attemptCleanup: false, out list);
						if (list != null)
						{
							value = new CachedList(list, factory);
						}
					}
					catch (ArgumentOutOfRangeException)
					{
						ULS.SendTraceTag(6369604u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Unable to get List with ID {0} from web {1}.", text, base.Url);
					}
					catch (FileNotFoundException)
					{
						ULS.SendTraceTag(6369605u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Unable to get List with ID {0} from web {1}.", text, base.Url);
					}
					catch (ArgumentException)
					{
						ULS.SendTraceTag(6369606u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Unable to get List with ID {0} from web {1}.", text, base.Url);
					}
					finally
					{
						CachedObjectFactoryUtils.DisposeOfWebIfNecessary(superReaderIdentityWeb);
						CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(superReaderSite);
					}
				}
				childListsByGuid[text] = value;
				AdjustEstimatedSize(text);
				childListsByGuidSize += CachedObjectUtils.EstimateSize(text);
				if (value != null)
				{
					AdjustEstimatedSize(value.EstimatedSize, updateCacheTotal: false);
					childListsByGuidSize += value.EstimatedSize;
				}
				AdjustEstimatedSize(35L, updateCacheTotal: true);
				childListsByGuidSize += 35L;
			}
			return value;
		}
	}

	public ICachedList GetChildList(string listName)
	{
		ICachedList value = null;
		checked
		{
			if (!childLists.TryGetValue(listName, out value))
			{
				SPSite superReaderSite = factory.SuperReaderSite;
				SPWeb superReaderIdentityWeb = GetSuperReaderIdentityWeb(superReaderSite);
				try
				{
					SPListCollection lists = superReaderIdentityWeb.Lists;
					SPList sPList = null;
					if (lists != null)
					{
						sPList = lists[listName];
					}
					if (sPList != null)
					{
						value = new CachedList(sPList, factory);
					}
				}
				catch (ArgumentOutOfRangeException)
				{
					ULS.SendTraceTag(6369607u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Unable to get List named {0} from web {1}.", listName, base.Url);
				}
				catch (ArgumentException)
				{
					ULS.SendTraceTag(6369608u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Unable to get List named {0} from web {1}.", listName, base.Url);
				}
				finally
				{
					CachedObjectFactoryUtils.DisposeOfWebIfNecessary(superReaderIdentityWeb);
					CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(superReaderSite);
				}
				childLists[listName] = value;
				AdjustEstimatedSize(listName);
				childListsSize += CachedObjectUtils.EstimateSize(listName);
				if (value != null)
				{
					AdjustEstimatedSize(value.EstimatedSize, updateCacheTotal: false);
					childListsSize += value.EstimatedSize;
				}
				AdjustEstimatedSize(35L, updateCacheTotal: true);
				childListsSize += 35L;
			}
			return value;
		}
	}

	public void RemoveListsFromWeb()
	{
		childLists = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, ICachedList>();
		checked
		{
			AdjustEstimatedSize(childListsSize * -1);
			childListsByGuid = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, ICachedList>();
			AdjustEstimatedSize(childListsByGuidSize * -1);
			childListsByUrl = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, ICachedList>();
			AdjustEstimatedSize(childListsByUrlSize * -1);
			ULS.SendTraceTag(6369609u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "RemoveListsFromWeb : Removing list from web with id = '{0}' url = '{1}'.", base.AreaId, base.Url);
		}
	}

	public string GetEffectiveAvailablePageLayoutsString(ICachedObjectFactory factory)
	{
		string empty = string.Empty;
		ICachedArea cachedArea = this;
		do
		{
			empty = ((!cachedArea.Properties.ContainsKey("__PageLayouts")) ? "" : (cachedArea.Properties["__PageLayouts"] as string));
			if (cachedArea.ParentID != null)
			{
				cachedArea = factory.CreateObjectFromID(cachedArea.ParentID, NodeTypes.Area, null) as CachedArea;
			}
		}
		while (cachedArea != null && PublishingWeb.IsPropertyInherited(empty));
		return empty;
	}

	public string GetEffectiveDefaultPageLayoutString()
	{
		ICachedArea cachedArea = this;
		string text = string.Empty;
		if (cachedArea.Properties.ContainsKey("__DefaultPageLayout"))
		{
			text = cachedArea.Properties["__DefaultPageLayout"] as string;
		}
		while (PublishingWeb.IsPropertyInherited(text) && cachedArea.Parent != null)
		{
			cachedArea = cachedArea.Parent as CachedArea;
			text = ((!cachedArea.Properties.ContainsKey("__DefaultPageLayout")) ? string.Empty : (cachedArea.Properties["__DefaultPageLayout"] as string));
		}
		return string.IsNullOrEmpty(text) ? "" : text;
	}

	public string GetEffectiveNewPageUrlToken()
	{
		ICachedArea cachedArea = this;
		string text = string.Empty;
		if (cachedArea.Properties.ContainsKey("__NewPageUrlToken"))
		{
			text = cachedArea.Properties["__NewPageUrlToken"] as string;
		}
		while (PublishingWeb.IsPropertyInherited(text) && cachedArea.Parent != null)
		{
			cachedArea = cachedArea.Parent as CachedArea;
			text = ((!cachedArea.Properties.ContainsKey("__NewPageUrlToken")) ? string.Empty : (cachedArea.Properties["__NewPageUrlToken"] as string));
		}
		return string.IsNullOrEmpty(text) ? "NewPage" : text;
	}

	internal static SPWeb GetIdentityWeb(Guid webId, SPSite elevatedSite, bool isSuperUser)
	{
		Hashtable hashtable = null;
		hashtable = ((!isSuperUser) ? CachedObjectFactory.SuperReaderSiteWebHashtableForRequest : CachedObjectFactory.SuperUserSiteWebHashtableForRequest);
		string key = webId.ToString() + elevatedSite.ID.ToString();
		SPWeb sPWeb = hashtable[key] as SPWeb;
		if (sPWeb == null)
		{
			sPWeb = (SPWeb)(hashtable[key] = elevatedSite.OpenWeb(webId));
		}
		return sPWeb;
	}

	private SPWeb GetSuperReaderIdentityWeb(SPSite site)
	{
		return GetIdentityWeb(base.WebId, site, isSuperUser: false);
	}

	private SPWeb GetSuperUserIdentityWeb(SPSite site)
	{
		return GetIdentityWeb(base.WebId, site, isSuperUser: true);
	}

	private void PopulatedCatalogSettings(string url)
	{
		if (catalogSettingsCache == null)
		{
			return;
		}
		List<CatalogConnectionSettings> list = (List<CatalogConnectionSettings>)CatalogConnectionManager.ReadFromPropertyBag(webProperties, url);
		if (list == null || list.Count <= 0)
		{
			return;
		}
		foreach (CatalogConnectionSettings item in list)
		{
			CachedCatalogInfo cachedCatalogInfo = new CachedCatalogInfo();
			string cacheKey = CachedCatalogInfo.GetCacheKey(item);
			if (!item.RewriteCatalogItemUrls || string.IsNullOrEmpty(cacheKey))
			{
				continue;
			}
			if (string.IsNullOrWhiteSpace(item.CatalogItemUrlRewriteTemplate))
			{
				ULS.SendTraceTag(6369610u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.High, "Incorrect configuration for connection {0}. Rewrite was specified but no rewrite template was provided", item.CatalogUrl);
				continue;
			}
			string empty = string.Empty;
			string text = (string.IsNullOrEmpty(item.ConnectedWebServerRelativeUrl) ? CatalogUrlRewriter.contextToken : item.ConnectedWebServerRelativeUrl.TrimEnd('/'));
			empty = ((!string.IsNullOrEmpty(item.CatalogTaxonomyManagedProperty) && !item.IsManualCatalogItemUrlRewriteTemplate) ? string.Format(CultureInfo.InvariantCulture, CatalogUrlRewriter.FriendlyUrlFormat, new object[3]
			{
				text,
				item.CatalogTaxonomyManagedProperty,
				item.CatalogItemUrlRewriteTemplate.Trim('/')
			}) : string.Format(CultureInfo.InvariantCulture, CatalogUrlRewriter.RegularUrlFormat, new object[2]
			{
				text,
				item.CatalogItemUrlRewriteTemplate.Trim('/')
			}));
			cachedCatalogInfo.CatalogUrlTemplate = empty;
			cachedCatalogInfo.NavWebUrlCacheId = (string.IsNullOrEmpty(item.ConnectedWebServerRelativeUrl) ? CatalogUrlRewriter.contextToken : text.ToUpperInvariant());
			cachedCatalogInfo.ResultSourceId = item.ResultSourceId;
			cachedCatalogInfo.CatalogUrl = item.CatalogUrl;
			catalogSettingsCache[cacheKey] = cachedCatalogInfo;
			AdjustEstimatedSize(cachedCatalogInfo);
			if (catalogQueryProperties == null)
			{
				catalogQueryProperties = new List<string>(CatalogConnectionManager.RequiredCatalogProperties);
			}
			catalogQueryProperties.AddRange(item.GetCatalogItemPrimaryKeyProperties(getManualRuleProperties: true));
			catalogQueryProperties.Add(item.CatalogTaxonomyManagedProperty);
		}
	}

	private void LoadSiteServicesAddinsSettings(string url)
	{
		if (siteServicesAddinsSettingsCache == null)
		{
			return;
		}
		IEnumerable<AddinSettings> enumerable = SiteServicesAddins.ReadFromPropertyBag(webProperties, url);
		if (enumerable == null)
		{
			return;
		}
		foreach (AddinSettings item in enumerable)
		{
			siteServicesAddinsSettingsCache.Add(item.Id, item);
			AdjustEstimatedSize(item);
		}
	}
}
