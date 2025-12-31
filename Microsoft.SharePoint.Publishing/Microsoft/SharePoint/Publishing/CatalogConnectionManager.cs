using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Administration.Query;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.Query.Rules;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing;

public sealed class CatalogConnectionManager : ICatalogResultSource
{
	private const string CatalogConfigPropertyBagKey = "_catalogsourcesconfig";

	private const string CatalogCategoryQueryTemplateFormat = " {{?{0}:{{Tag}}}}";

	private const string CatalogItemQueryTemplateFormat = " {{?{0}:{{URLTOKEN{1}}}}}";

	internal const SPBasePermissions RightsRequiredToConnect = SPBasePermissions.ManagePermissions | SPBasePermissions.ManageWeb;

	private CatalogInfoCollection internalCollection;

	private SPSite currentSite;

	private static string resultSourceQueryTemplateBase = "{searchTerms?} (contentclass:sts_listitem OR IsDocument:True)";

	private static string resultSourceQueryTemplateCatalogPart = " SPSiteUrl:{0} ListId:{1}";

	private static string resultSourceQueryTemplateCatalogPartUrlFallback = " Path:{0}";

	private SearchServiceApplicationProxy searchProxy;

	private static string[] requiredCatalogProperties = new string[9] { "UsageAnalyticsId", "spSiteUrl", "Path", "SiteId", "WebId", "ListID", "SeoBrowserTitleOWSTEXT", "SeoKeywordsOWSTEXT", "SeoMetaDescriptionOWSTEXT" };

	internal IEnumerable<CatalogConnectionSettings> AllSources => internalCollection.GetAll();

	public List<CatalogConnectionSettings> ConnectedPublishingCatalogs => internalCollection.GetCatalogs()?.ToList();

	internal IEnumerable<CatalogConnectionSettings> SiteSources => internalCollection.GetSites();

	internal static string[] RequiredCatalogProperties => requiredCatalogProperties;

	private static bool AllowUserToCreateConnections
	{
		get
		{
			if (SPContext.Current == null || SPContext.Current.Web == null)
			{
				return false;
			}
			return SPContext.Current.Web.DoesUserHavePermissions(SPBasePermissions.ManagePermissions | SPBasePermissions.ManageWeb);
		}
	}

	internal SearchServiceApplicationProxy SearchProxy
	{
		get
		{
			if (searchProxy == null)
			{
				try
				{
					if (SPServiceContext.Current != null)
					{
						searchProxy = (SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current);
					}
					else
					{
						SPServiceContext context = SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, SPSiteSubscriptionIdentifier.Default);
						searchProxy = context.GetDefaultProxy(typeof(SearchServiceApplicationProxy)) as SearchServiceApplicationProxy;
					}
				}
				catch (SearchServiceNotFoundException ex)
				{
					ULS.SendTraceTag(927814u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "CatalogConfig.SearchProxy: Unable to get a valid reference to search service application proxy. Exception: '{0}'", ex.Message);
				}
				if (searchProxy.Id == Guid.Empty)
				{
					searchProxy = null;
					ULS.SendTraceTag(927815u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "CatalogConfig.SearchProxy: Unable to get a valid reference to search service application proxy. SearchProxy ID is Guid.Empty.");
				}
			}
			return searchProxy;
		}
	}

	public CatalogConnectionManager(SPSite site)
		: this(site, createResultSource: true)
	{
	}

	public CatalogConnectionManager(SPSite site, bool createResultSource)
	{
		if (SPContext.Current == null || SPContext.Current.Site == null)
		{
			CommonUtilities.ConfirmNotNull(site, "site");
		}
		internalCollection = (createResultSource ? new CatalogInfoCollection(this) : new CatalogInfoCollection());
		currentSite = ((site == null) ? SPContext.Current.Site : site);
		Synchronize();
	}

	internal static IEnumerable<CatalogConnectionSettings> ReadFromCachedPropertyBag(SPSite site = null)
	{
		ICacheManager cacheManager = null;
		if (SPContext.Current == null || SPContext.Current.Site == null)
		{
			if (site == null)
			{
				ULS.SendTraceTag(1048987u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Could not read from cache since there was no context site information");
				return null;
			}
			cacheManager = CacheManagerFactory.GetManager(site);
		}
		else
		{
			cacheManager = CacheManagerFactory.GetManagerForContextSite();
			site = SPContext.Current.Site;
		}
		if (cacheManager == null)
		{
			ULS.SendTraceTag(1048988u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "RewriteUrls:Site {0} was not cached", site.Url);
			return null;
		}
		ICachedObjectFactory objectFactory = cacheManager.ObjectFactory;
		ICachedArea rootArea = objectFactory.RootArea;
		return ReadFromPropertyBag(rootArea.Properties, site.Url);
	}

	internal static IEnumerable<CatalogConnectionSettings> ReadFromPropertyBag(Hashtable siteProperties, string siteUrl)
	{
		CommonUtilities.ConfirmNotNull(siteProperties, "siteProperties");
		if (!siteProperties.ContainsKey("_catalogsourcesconfig"))
		{
			ULS.SendTraceTag(824410u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CatalogConfig.ReadFromPropertyBag; Catalog configurations don't exist for site collection {0}.", siteUrl);
			return null;
		}
		string text = siteProperties["_catalogsourcesconfig"] as string;
		if (string.IsNullOrEmpty(text))
		{
			ULS.SendTraceTag(824411u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CatalogConfig.ReadFromPropertyBag; Catalog configurations of site collection {0} is currently null or empty.", siteUrl);
			return null;
		}
		List<CatalogConnectionSettings> list = CommonUtilities.DeserializeObjectFromXml<List<CatalogConnectionSettings>>(text);
		if (list == null)
		{
			ULS.SendTraceTag(824412u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CatalogConfig.ReadFromPropertyBag; Deserialize catalog source configurations of site collection {0} failed.", siteUrl);
			return null;
		}
		list.RemoveAll((CatalogConnectionSettings info) => string.IsNullOrEmpty(info.CatalogUrl));
		ULS.SendTraceTag(824413u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CatalogConfig.ReadFromPropertyBag; Read catalog source configurations of site collection {0}.", siteUrl);
		return list;
	}

	public void AddCatalogConnection(CatalogConnectionSettings catalogInfo)
	{
		AddCatalogConnection(catalogInfo, null, string.Empty, string.Empty, isCustomCatalogItemUrlRewriteTemplate: false);
	}

	public void AddCatalogConnection(CatalogConnectionSettings catalogInfo, string[] orderedPropertiesForUrlRewrite, string webUrl, string catalogTaxonomyManagedProperty)
	{
		string catalogItemUrlRewriteTemplate = string.Empty;
		if (orderedPropertiesForUrlRewrite != null && orderedPropertiesForUrlRewrite.Length > 0)
		{
			catalogItemUrlRewriteTemplate = CatalogConnectionSettings.GetCatalogRuleFromPrimaryKeyProperties(orderedPropertiesForUrlRewrite);
		}
		AddCatalogConnection(catalogInfo, catalogItemUrlRewriteTemplate, webUrl, catalogTaxonomyManagedProperty, isCustomCatalogItemUrlRewriteTemplate: false);
	}

	public void AddCatalogConnection(CatalogConnectionSettings catalogInfo, string catalogItemUrlRewriteTemplate, string webServerRelativeUrl, string catalogTaxonomyManagedProperty, bool isCustomCatalogItemUrlRewriteTemplate)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("AddCatalogConnection", TaggingUtilities.ReserveTag(6162444u), TaggingUtilities.ReserveTag(6162447u), TaggingUtilities.ReserveTag(6162445u));
		try
		{
			CommonUtilities.ConfirmNotNull(catalogInfo, "catalogInfo");
			CommonUtilities.ConfirmNotNullOrEmptyString(catalogInfo.CatalogUrl, "CatalogUrl");
			if (!string.IsNullOrWhiteSpace(catalogItemUrlRewriteTemplate) && (!string.IsNullOrEmpty(catalogTaxonomyManagedProperty) || isCustomCatalogItemUrlRewriteTemplate))
			{
				catalogInfo.RewriteCatalogItemUrls = true;
				catalogInfo.CatalogItemUrlRewriteTemplate = catalogItemUrlRewriteTemplate;
				catalogInfo.CatalogTaxonomyManagedProperty = catalogTaxonomyManagedProperty;
				catalogInfo.IsManualCatalogItemUrlRewriteTemplate = isCustomCatalogItemUrlRewriteTemplate;
			}
			else if (catalogInfo.RewriteCatalogItemUrls && string.IsNullOrWhiteSpace(catalogInfo.CatalogItemUrlRewriteTemplate))
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6162446u), "CatalogConfig.AddCatalogSource; catalogInfo.CatalogItemUrlRewriteTemplate is null or white space ");
				throw new ArgumentException(Resources.GetString("CatalogUrlTemplateInvalid"));
			}
			if (!string.IsNullOrWhiteSpace(webServerRelativeUrl))
			{
				catalogInfo.ConnectedWebServerRelativeUrl = webServerRelativeUrl;
			}
			if (internalCollection.Add(catalogInfo))
			{
				ULS.SendTraceTag(6162447u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CatalogConfig.AddCatalogSource; a new catalog configuration with url {0} has been added.", catalogInfo.CatalogUrl);
				sPReliabilityMonitor.Success();
				return;
			}
			sPReliabilityMonitor.ExpectedFailure(824404u, $"CatalogConfig.AddCatalogSource; Unable to add a catalog configuration: {catalogInfo.CatalogUrl} which already exists.");
			throw new SPException(Resources.GetString("IBCatalogDiscoveryAddCatalogError"));
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
	}

	public void UpdateCatalogConnection(CatalogConnectionSettings catalogInfo)
	{
		CommonUtilities.ConfirmNotNull(catalogInfo, "catalogInfo");
		if (internalCollection.Update(catalogInfo))
		{
			ULS.SendTraceTag(824405u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CatalogConfig.UpdateCatalogSource; Catalog configuration with url {0} has been updated.", catalogInfo.CatalogUrl);
			return;
		}
		ULS.SendTraceTag(824406u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CatalogConfig.UpdateCatalogSource; Unable to update a catalog configuration which does't exist.");
		throw new SPException(Resources.GetString("IBCatalogDiscoveryUpdateCatalogError"));
	}

	public void DeleteCatalogConnection(string catalogPath)
	{
		CommonUtilities.ConfirmNotNull(catalogPath, "catalogPath");
		if (internalCollection.Delete(catalogPath))
		{
			ULS.SendTraceTag(824407u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CatalogConfig.DeleteCatalogSource; Delete a catalog configuration with url {0}.", catalogPath);
		}
		else
		{
			ULS.SendTraceTag(824408u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CatalogConfig.DeleteCatalogSource; Unable to delete a catalog configuration which does't exist.");
		}
	}

	public bool Contains(string catalogPath)
	{
		CommonUtilities.ConfirmNotNullOrEmptyString(catalogPath, "catalogPath");
		return internalCollection.Contains(catalogPath);
	}

	public CatalogConnectionSettings GetCatalogConnectionSettings(string catalogPath)
	{
		CommonUtilities.ConfirmNotNullOrEmptyString(catalogPath, "catalogPath");
		return internalCollection.GetCatalog(catalogPath);
	}

	public void Update()
	{
		if (!currentSite.UserIsSiteAdminInSystem && AllowUserToCreateConnections)
		{
			SPSite sPSite = currentSite;
			CommonUtilities.RunWithElevatedSite(currentSite, allowUnsafeUpdates: false, delegate(SPSite elevatedSite)
			{
				currentSite = elevatedSite;
				UpdateCore();
			});
			currentSite = sPSite;
		}
		else
		{
			UpdateCore();
		}
	}

	internal void UpdateCore()
	{
		Synchronize();
		WriteToPropertyBag(currentSite, internalCollection.GetAll());
		ULS.SendTraceTag(824409u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CatalogConfig.Update; Upload catalog configurations to property bag.");
	}

	private static IEnumerable<CatalogConnectionSettings> ReadFromPropertyBag(SPSite site)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		CommonUtilities.ConfirmNotNull(site.RootWeb, "site.RootWeb");
		return ReadFromPropertyBag(site.RootWeb.AllProperties, site.Url);
	}

	private static void WriteToPropertyBag(SPSite site, IEnumerable<CatalogConnectionSettings> infosToSerialize)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		CommonUtilities.ConfirmNotNull(site.RootWeb, "site.RootWeb");
		CommonUtilities.ConfirmNotNull(site.RootWeb.AllProperties, "site.RootWeb.AllProperties");
		string value = CommonUtilities.SerializeObjectToXml(infosToSerialize.ToList());
		site.RootWeb.Properties["_catalogsourcesconfig"] = value;
		site.RootWeb.Properties.Update();
		ULS.SendTraceTag(824414u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CatalogConfig.WriteToPropertyBag; Write catalog source configurations back to site collection {0}.", site.Url);
	}

	internal void Synchronize()
	{
		IEnumerable<CatalogConnectionSettings> enumerable = ReadFromPropertyBag(currentSite);
		if (enumerable == null)
		{
			ULS.SendTraceTag(1585697u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CatalogConfig.Synchronize; Catalogs added for the first time. Synchronize to create query rules.");
		}
		internalCollection.Merge(enumerable);
		ULS.SendTraceTag(902050u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CatalogConfig.Synchronize; Synchronize catalog configurations with property bag.");
	}

	private static string GetCatalogSourceQueryTemplate(CatalogConnectionSettings catalogInfo)
	{
		if (catalogInfo == null)
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder(resultSourceQueryTemplateBase);
		if (!string.IsNullOrWhiteSpace(catalogInfo.CatalogSiteUrl))
		{
			stringBuilder.AppendFormat(CultureInfo.InvariantCulture, resultSourceQueryTemplateCatalogPart, new object[2]
			{
				SearchUtilities.PrepValueForSearch(catalogInfo.CatalogSiteUrl),
				SearchUtilities.PrepIdValueForSearch(catalogInfo.CatalogId)
			});
		}
		else
		{
			stringBuilder.AppendFormat(CultureInfo.InvariantCulture, resultSourceQueryTemplateCatalogPartUrlFallback, new object[1] { SearchUtilities.PrepValueForSearch(catalogInfo.CatalogUrl) });
		}
		if (!string.IsNullOrEmpty(catalogInfo.CatalogTaxonomyManagedProperty))
		{
			stringBuilder.AppendFormat(CultureInfo.InvariantCulture, " {{?{0}:{{Tag}}}}", new object[1] { catalogInfo.CatalogTaxonomyManagedProperty });
		}
		return stringBuilder.ToString();
	}

	void ICatalogResultSource.AddOrUpdateCatalogResultSource(CatalogConnectionSettings catalogInfo)
	{
		if (SearchProxy != null)
		{
			FederationManager federationManager = new FederationManager(SearchProxy);
			Source source = null;
			SearchObjectOwner owner = new SearchObjectOwner(SearchObjectLevel.SPSite, currentSite.RootWeb);
			if (catalogInfo.ResultSourceId != Guid.Empty)
			{
				source = federationManager.GetSource(catalogInfo.ResultSourceId, owner);
			}
			if (source == null)
			{
				ULS.SendTraceTag(1389833u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CatalogConfig.AddOrUpdateCatalogResultSource: Did not find a result source for catalog {0}. Creating one now.", catalogInfo.CatalogName);
				source = federationManager.CreateSource(owner);
				source.Name = Resources.GetFormattedString("CatalogResultSourceName", catalogInfo.CatalogName);
			}
			string catalogSourceQueryTemplate = GetCatalogSourceQueryTemplate(catalogInfo);
			if (source.QueryTransform == null)
			{
				source.CreateQueryTransform(catalogSourceQueryTemplate);
			}
			else
			{
				QueryTransformProperties overrideProperties = new QueryTransformProperties();
				source.QueryTransform.QueryTemplate = catalogSourceQueryTemplate;
				source.QueryTransform.OverrideProperties = overrideProperties;
			}
			source.ProviderId = Microsoft.Office.Server.Search.Administration.Query.SearchProvider.LocalSharePointProviderGuid;
			source.MaximumResponseLength = Source.DefaultMaximumResponseLength;
			source.Activate();
			source.Commit();
			catalogInfo.ResultSourceId = source.Id;
			ULS.SendTraceTag(927810u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CatalogConfig.AddOrUpdateCatalogResultSource: Result source '{0}' added/updated for catalog '{1}'. source.Active = {2}", source.Id, catalogInfo.CatalogName, source.Active);
		}
		else
		{
			ULS.SendTraceTag(927811u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "CatalogConfig.AddOrUpdateCatalogResultSource: Unable to update query rule for catalog '{0}' because search proxy is unavailable.", catalogInfo.CatalogName);
		}
	}

	void ICatalogResultSource.RemoveCatalogResultSource(CatalogConnectionSettings catalogInfo)
	{
		if (catalogInfo.ResultSourceId == Guid.Empty)
		{
			ULS.SendTraceTag(1954056u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CatalogConfig.RemoveCatalogResultSource: Did not find a result source for catalog {0}.", catalogInfo.CatalogName);
		}
		else if (SearchProxy != null)
		{
			FederationManager federationManager = new FederationManager(SearchProxy);
			SearchObjectOwner owner = new SearchObjectOwner(SearchObjectLevel.SPSite, currentSite.RootWeb);
			Source source = federationManager.GetSource(catalogInfo.ResultSourceId, owner);
			if (source != null)
			{
				federationManager.RemoveSource(source);
			}
		}
		else
		{
			ULS.SendTraceTag(1954057u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "CatalogConfig.RemoveCatalogResultSource: Unable to remove source for catalog '{0}' because search proxy is unavailable.", catalogInfo.CatalogName);
		}
	}
}
