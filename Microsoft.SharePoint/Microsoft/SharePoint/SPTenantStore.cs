using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SPTenantStore : IDisposable
{
	internal static class SpoCommonHelper
	{
		internal static void ValidateGuidAgainstEmpty(string message, Guid guid)
		{
			if (guid == Guid.Empty)
			{
				throw new ArgumentNullException(message);
			}
		}
	}

	internal static class SPODiagnosticsCategoryNames
	{
		internal static string TenantOM = "Tenant OM";
	}

	internal static class SPODiagnosticsService
	{
		internal static ULSTraceLevel TraceSeverityToULSTraceLevel(TraceSeverity severity)
		{
			return severity switch
			{
				TraceSeverity.High => ULSTraceLevel.High, 
				TraceSeverity.Medium => ULSTraceLevel.Medium, 
				TraceSeverity.Monitorable => ULSTraceLevel.Monitorable, 
				TraceSeverity.None => ULSTraceLevel.Verbose, 
				TraceSeverity.Unexpected => ULSTraceLevel.Unexpected, 
				TraceSeverity.Verbose => ULSTraceLevel.Verbose, 
				TraceSeverity.VerboseEx => ULSTraceLevel.VerboseEx, 
				_ => ULSTraceLevel.Medium, 
			};
		}

		internal static ULSTraceLevel EventSeverityToULSTraceLevel(EventSeverity severity)
		{
			return severity switch
			{
				EventSeverity.Error => ULSTraceLevel.High, 
				EventSeverity.ErrorCritical => ULSTraceLevel.Monitorable, 
				EventSeverity.ErrorSecurityBreach => ULSTraceLevel.Monitorable, 
				EventSeverity.ErrorServiceUnavailable => ULSTraceLevel.Monitorable, 
				EventSeverity.FailureAudit => ULSTraceLevel.Medium, 
				EventSeverity.Information => ULSTraceLevel.Medium, 
				EventSeverity.None => ULSTraceLevel.Verbose, 
				EventSeverity.Success => ULSTraceLevel.Verbose, 
				EventSeverity.SuccessAudit => ULSTraceLevel.Medium, 
				EventSeverity.Verbose => ULSTraceLevel.Verbose, 
				EventSeverity.Warning => ULSTraceLevel.Medium, 
				_ => ULSTraceLevel.Medium, 
			};
		}

		internal static void WriteTraceTag(uint tag, string category, TraceSeverity severity, string message, params object[] values)
		{
			ULS.SendTraceTag(tag, ULSCat.msoulscat_WSS_General, TraceSeverityToULSTraceLevel(severity), message, values);
		}

		internal static void WriteEventTag(uint tag, string category, EventSeverity severity, string message, params object[] values)
		{
			ULS.SendTraceTag(tag, ULSCat.msoulscat_WSS_General, EventSeverityToULSTraceLevel(severity), message, values);
		}
	}

	private class FlightEntry
	{
		public DateTime TimeStamp { get; set; }

		public bool FlightValue { get; set; }

		public FlightEntry(bool flightValue)
		{
			TimeStamp = DateTime.UtcNow;
			FlightValue = flightValue;
		}
	}

	public const string PropertyName_AdOU = "AdOU";

	public const string PropertyName_DisplayName = "DisplayName";

	public const string PropertyName_SubscriptionName = "SubscriptionName";

	public const string PropertyName_DsFqdn = "DsFqdn";

	public const string PropertyName_VerifiedDomainName = "VerifiedDomainName";

	public const string PropertyName_ReleaseTrack = "ReleaseTrack";

	internal const string PropertyName_AllFeaturePacks = "AllFeaturePacks_47EF919C-588D-4cfc-A552-762F746A5127";

	public const string PropertyName_AutoQuota = "AutoQuotaEnabled";

	internal const string PropertyName_LastSubscriptionQuotaNotification = "LastSubscriptionQuotaNotification";

	internal const string PropertyName_SubscriptionLockedDueToOverUsage = "SubscriptionLockedDueToOverUsage";

	private Guid m_companyId;

	private Guid m_siteSubscriptionId;

	private SPSite m_fundamentalSite;

	private bool m_propertiesFresh;

	private Hashtable m_fundamentalSitePropertyBag;

	private static int flightCacheTTLInSeconds = 900;

	private static SPVolatileCache<string, FlightEntry> cacheFlight = new SPVolatileCache<string, FlightEntry>();

	public static bool UseTenantStoreForTenantMetadata
	{
		get
		{
			return GetFlightValue(FundamentalSiteConstants.UseTenantStoreForTenantMetadataPropertyName, defaultValue: true);
		}
		set
		{
			SetPropertyToFarm(FundamentalSiteConstants.UseTenantStoreForTenantMetadataPropertyName, value);
		}
	}

	public static bool UseTenantStoreForHeartbeatTenantsOnly
	{
		get
		{
			return GetFlightValue(FundamentalSiteConstants.UseTenantStoreForHeartbeatTenantsOnlyPropertyName);
		}
		set
		{
			SetPropertyToFarm(FundamentalSiteConstants.UseTenantStoreForHeartbeatTenantsOnlyPropertyName, value);
		}
	}

	public static bool UseTenantStoreForFeaturePacks
	{
		get
		{
			return GetFlightValue(FundamentalSiteConstants.UseTenantStoreForFeaturePacksPropertyName, defaultValue: true);
		}
		set
		{
			SetPropertyToFarm(FundamentalSiteConstants.UseTenantStoreForFeaturePacksPropertyName, value);
		}
	}

	public static bool BypassSubscriptionSettingsServiceOnWrite
	{
		get
		{
			return GetFlightValue(FundamentalSiteConstants.BypassSubscriptionSettingsServiceOnWritePropertyName);
		}
		set
		{
			SetPropertyToFarm(FundamentalSiteConstants.BypassSubscriptionSettingsServiceOnWritePropertyName, value);
		}
	}

	public static bool IsSubscriptionSettingsServiceMigrated
	{
		get
		{
			return GetFlightValue(FundamentalSiteConstants.IsSubscriptionSettingsServiceMigratedPropertyName);
		}
		set
		{
			SetPropertyToFarm(FundamentalSiteConstants.IsSubscriptionSettingsServiceMigratedPropertyName, value);
		}
	}

	public static bool ShouldReadFromTenantStore
	{
		get
		{
			return GetFlightValue(FundamentalSiteConstants.ShouldReadFromTenantStorePropertyName, defaultValue: true);
		}
		set
		{
			SetPropertyToFarm(FundamentalSiteConstants.ShouldReadFromTenantStorePropertyName, value);
		}
	}

	public static bool FastReadFromTenantStore
	{
		get
		{
			return GetFlightValue(FundamentalSiteConstants.FastReadFromTenantStorePropertyName, defaultValue: true);
		}
		set
		{
			SetPropertyToFarm(FundamentalSiteConstants.FastReadFromTenantStorePropertyName, value);
		}
	}

	public Guid CompanyId => m_companyId;

	public Guid SiteSubscriptionId
	{
		get
		{
			if (m_siteSubscriptionId == Guid.Empty)
			{
				if (m_fundamentalSite == null || m_fundamentalSite.SiteSubscription == null)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "There is no site subscription id defined for this tenant object [CompanyId={0}].", new object[1] { CompanyId }));
				}
				m_siteSubscriptionId = m_fundamentalSite.SiteSubscription.Id.Id;
			}
			return m_siteSubscriptionId;
		}
	}

	public Guid DatabaseId => Database.Id;

	public SPContentDatabase Database
	{
		get
		{
			if (m_fundamentalSite != null && m_fundamentalSite.ContentDatabase != null)
			{
				return m_fundamentalSite.ContentDatabase;
			}
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "There is no content database defined for this tenant object [CompanyId={0}].", new object[1] { CompanyId }));
		}
	}

	public string DatabaseName
	{
		get
		{
			if (m_fundamentalSite != null && m_fundamentalSite.ContentDatabase != null)
			{
				return m_fundamentalSite.ContentDatabase.Name;
			}
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "There is no content database defined for this tenant object [CompanyId={0}].", new object[1] { CompanyId }));
		}
	}

	public SPSiteSubscription SiteSubscription => FundamentalSite.SiteSubscription;

	private SPSite FundamentalSite
	{
		get
		{
			if (m_fundamentalSite != null)
			{
				return m_fundamentalSite;
			}
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "There is no fundamental site defined for this tenant object [CompanyId={0}].", new object[1] { CompanyId }));
		}
	}

	public SPWeb FundamentalWeb => FundamentalSite.RootWeb;

	public SPServiceContext ServiceContext => SPServiceContext.GetContext(FundamentalSite);

	public bool IsNewTenant
	{
		get
		{
			if (SiteSubscription == null || SiteSubscription.Sites == null)
			{
				throw new InvalidOperationException("The SiteSubscription is not initialized correctly.");
			}
			return SiteSubscription.Sites.Count <= 1;
		}
	}

	internal static Guid DefaultPropertySetId => Guid.Empty;

	internal static long DefaultVersion => 1L;

	public static SPTenantStore LoadFromSiteSubscriptionId(Guid siteSubscriptionId)
	{
		if (siteSubscriptionId == Guid.Empty)
		{
			throw new ArgumentNullException("siteSubscriptionId");
		}
		return new SPTenantStore(LoadSPSite(Guid.Empty, GetFundamentalSiteUrl(siteSubscriptionId)));
	}

	public static SPTenantStore TryLoadFromSiteSubscriptionId(Guid siteSubscriptionId)
	{
		try
		{
			return LoadFromSiteSubscriptionId(siteSubscriptionId);
		}
		catch (FileNotFoundException)
		{
			ULS.SendTraceTag(6838494u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SubscriptionId: {0}", siteSubscriptionId);
			return null;
		}
		catch (DirectoryNotFoundException)
		{
			ULS.SendTraceTag(6838495u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SubscriptionId: {0}", siteSubscriptionId);
			return null;
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(6838496u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SubscriptionId: {3}\nError when attempting to open SPTenantStore. {0}\n{1}\n{2}", ex3.GetType(), ex3.Message, ex3.StackTrace, siteSubscriptionId);
			return null;
		}
	}

	public static SPTenantStore LoadFromCompanyId(Guid companyId)
	{
		if (companyId == Guid.Empty)
		{
			throw new ArgumentNullException("companyId");
		}
		return new SPTenantStore(LoadSPSite(Guid.Empty, GetFundamentalSiteUrl(companyId)));
	}

	public static SPTenantStore TryLoadFromCompanyId(Guid companyId)
	{
		try
		{
			return LoadFromCompanyId(companyId);
		}
		catch (FileNotFoundException)
		{
			ULS.SendTraceTag(6838497u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "File not found exception when attempting to open SPTenantStore from subscription");
			return null;
		}
		catch (DirectoryNotFoundException)
		{
			ULS.SendTraceTag(6838498u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Directory not found exception when attempting to open SPTenantStore from subscription");
			return null;
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(6838499u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Error when attempting to open SPTenantStore. {0}\n{1}\n{2}", ex3.GetType(), ex3.Message, ex3.StackTrace);
			return null;
		}
	}

	public static SPTenantStore LoadFromWorkItem(SPWorkItem workItem)
	{
		if (workItem == null)
		{
			throw new ArgumentNullException("workItem");
		}
		return LoadFromSiteId(workItem.SiteId);
	}

	public static SPTenantStore LoadFromSiteId(Guid siteId)
	{
		if (siteId == Guid.Empty)
		{
			throw new ArgumentNullException("siteId");
		}
		return new SPTenantStore(LoadSPSite(siteId, null));
	}

	public static SPTenantStore CreateOrLoad(Guid companyId)
	{
		if (companyId == Guid.Empty)
		{
			throw new ArgumentNullException("companyId");
		}
		return CreateOrLoad(companyId, companyId);
	}

	public static SPTenantStore CreateOrLoad(Guid companyId, Guid siteSubscriptionId)
	{
		if (companyId == Guid.Empty)
		{
			throw new ArgumentNullException("companyId");
		}
		if (siteSubscriptionId == Guid.Empty)
		{
			siteSubscriptionId = companyId;
		}
		return new SPTenantStore(EnsureSite(companyId, siteSubscriptionId));
	}

	public static bool Exists(Guid companyId)
	{
		using SPTenantStore sPTenantStore = TryLoadFromCompanyId(companyId);
		if (sPTenantStore == null)
		{
			return false;
		}
		return true;
	}

	public void RefreshTenantStore()
	{
		RefreshFundamentalSite(force: true);
	}

	private void RefreshFundamentalSite(bool force)
	{
		if (force)
		{
			m_propertiesFresh = false;
		}
		if (!m_propertiesFresh && m_fundamentalSite != null)
		{
			if (m_fundamentalSite.SiteSubscription == null)
			{
				throw new InvalidOperationException("m_fundamentalSite");
			}
			if (m_companyId == Guid.Empty)
			{
				throw new InvalidOperationException("m_companyId");
			}
			string output = string.Format(CultureInfo.InvariantCulture, "SPTenantStore: RefreshTenantStore invoked for Tenant=[{0}]", new object[1] { m_companyId.ToString() });
			ULS.SendTraceTag(4745409u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, output);
			if (m_siteSubscriptionId == Guid.Empty)
			{
				m_siteSubscriptionId = m_companyId;
			}
			m_fundamentalSite.Dispose();
			m_fundamentalSite = LoadSPSiteByUrl(GetFundamentalSiteUrl(m_companyId));
			m_fundamentalSitePropertyBag = null;
			m_propertiesFresh = true;
		}
	}

	private SPTenantStore(SPSite fundamentalSite)
	{
		if (fundamentalSite == null)
		{
			throw new ArgumentNullException("fundamentalSite");
		}
		if (fundamentalSite.PrimaryUri == null)
		{
			throw new ArgumentNullException("fundamentalSite#PrimaryUri");
		}
		string text = fundamentalSite.PrimaryUri.ToString();
		if (!text.StartsWith("http://FUNDAMENTAL_DONOTDELETE_", StringComparison.OrdinalIgnoreCase))
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Fundamental site URL [URL={0}] does not match correct pattern [pattern={1}]", new object[2] { text, "http://FUNDAMENTAL_DONOTDELETE_" }));
		}
		m_companyId = GetCompanyIdFromUrl(text);
		m_fundamentalSite = fundamentalSite;
	}

	private static Guid GetCompanyIdFromUrl(string url)
	{
		if (string.IsNullOrEmpty(url))
		{
			throw new ArgumentNullException("url");
		}
		if (!url.StartsWith("http://FUNDAMENTAL_DONOTDELETE_", StringComparison.OrdinalIgnoreCase))
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Fundamental site URL [URL={0}] does not match correct pattern [pattern={1}]", new object[2] { url, "http://FUNDAMENTAL_DONOTDELETE_" }));
		}
		return new Guid(url.TrimEnd('/').Substring("http://FUNDAMENTAL_DONOTDELETE_".Length));
	}

	private static SPSite LoadSPSite(Guid siteId, string url)
	{
		if (siteId == Guid.Empty && string.IsNullOrEmpty(url))
		{
			throw new ArgumentException("At least one valid argument need to be specified.", "siteId_url");
		}
		SPSite sPSite = (string.IsNullOrEmpty(url) ? new SPSite(siteId, SPUserToken.SystemAccount) : new SPSite(url, SPUserToken.SystemAccount));
		if (sPSite != null && sPSite.SiteSubscription == null)
		{
			SPSite.InvalidateCacheEntry(new Uri(sPSite.Url), sPSite.ID);
			sPSite.Dispose();
			sPSite = (string.IsNullOrEmpty(url) ? new SPSite(siteId, SPUserToken.SystemAccount) : new SPSite(url, SPUserToken.SystemAccount));
		}
		return sPSite;
	}

	private static SPSite LoadSPSiteByUrl(string url)
	{
		return LoadSPSite(Guid.Empty, url);
	}

	private static SPSite LoadSPSiteById(Guid Id)
	{
		return LoadSPSite(Id, string.Empty);
	}

	private static SPTenantStore LoadFromFundamentalSiteId(Guid funsiteId)
	{
		if (funsiteId == Guid.Empty)
		{
			throw new ArgumentNullException("funsiteId");
		}
		return new SPTenantStore(LoadSPSite(funsiteId, string.Empty));
	}

	private static bool IsSiteProvisioned(string url)
	{
		if (!SPSite.Exists(new Uri(url), checkContentDb: true))
		{
			return false;
		}
		using SPSite sPSite = LoadSPSiteByUrl(url);
		if (sPSite == null || sPSite.RootWeb == null)
		{
			return false;
		}
		return sPSite.RootWeb.Provisioned;
	}

	private static SPSite EnsureSite(Guid companyId, Guid siteSubscriptionId)
	{
		SpoCommonHelper.ValidateGuidAgainstEmpty("companyId", companyId);
		SpoCommonHelper.ValidateGuidAgainstEmpty("siteSubscriptionId", siteSubscriptionId);
		SPWebApplication defaultWebApplicationOrThrow = GetDefaultWebApplicationOrThrow();
		string fundamentalSiteUrl = GetFundamentalSiteUrl(companyId);
		SPSite sPSite = null;
		if (IsSiteProvisioned(fundamentalSiteUrl))
		{
			SPODiagnosticsService.WriteTraceTag(4335045u, SPODiagnosticsCategoryNames.TenantOM, TraceSeverity.Medium, "Fundamental Site {0} fully created. Loading fundamental site...", fundamentalSiteUrl);
			sPSite = LoadSPSiteByUrl(fundamentalSiteUrl);
		}
		else
		{
			if (SPSite.Exists(new Uri(fundamentalSiteUrl)))
			{
				SPODiagnosticsService.WriteTraceTag(4335046u, SPODiagnosticsCategoryNames.TenantOM, TraceSeverity.High, "Fundamental Site {0} partially created. Force deletion of the site.", fundamentalSiteUrl);
				using (sPSite = LoadSPSiteByUrl(fundamentalSiteUrl))
				{
					sPSite.ContentDatabase.ForceDeleteSite(sPSite.ID, gradualDelete: true, restorable: false);
				}
			}
			SPSiteSubscription siteSubscription = SPSiteSubscription.Create(siteSubscriptionId);
			string name = WindowsIdentity.GetCurrent().Name;
			SPODiagnosticsService.WriteEventTag(3289u, SPODiagnosticsCategoryNames.TenantOM, EventSeverity.Information, "Creating Fundamental SiteCollection [SiteSubscriptionId={0}, Url={1}, Owner={2}].", siteSubscriptionId, fundamentalSiteUrl, WindowsIdentity.GetCurrent().Name);
			SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
			sPSiteCollectionAddParameters.CompatibilityLevel = 15;
			sPSiteCollectionAddParameters.SiteSubscription = siteSubscription;
			sPSiteCollectionAddParameters.SiteUrl = fundamentalSiteUrl;
			sPSiteCollectionAddParameters.Title = "Fundamental Site for SharePoint Tenants.";
			sPSiteCollectionAddParameters.Description = "This is the fundamental site for SharePoint Tenants.";
			sPSiteCollectionAddParameters.LCID = 1033u;
			sPSiteCollectionAddParameters.WebTemplate = "FunSite#0";
			sPSiteCollectionAddParameters.OwnerEmail = name;
			sPSiteCollectionAddParameters.OwnerLogin = name;
			sPSiteCollectionAddParameters.OwnerName = name;
			sPSiteCollectionAddParameters.SecondaryContactEmail = null;
			sPSiteCollectionAddParameters.SecondaryContactLogin = null;
			sPSiteCollectionAddParameters.SecondaryContactName = null;
			sPSiteCollectionAddParameters.UseHostHeaderAsSiteName = true;
			sPSiteCollectionAddParameters.CreateFromSiteMaster = true;
			SPSiteCollectionAddParameters sPSiteCollectionAddParameters2 = sPSiteCollectionAddParameters;
			OverrideCompatibilityRestriction(sPSiteCollectionAddParameters2);
			sPSite = defaultWebApplicationOrThrow.Sites.Add(sPSiteCollectionAddParameters2);
		}
		if (!sPSite.RootWeb.Provisioned)
		{
			SPODiagnosticsService.WriteTraceTag(4048586u, SPODiagnosticsCategoryNames.TenantOM, TraceSeverity.Unexpected, "The FunSite {0} is partially provisioned.", fundamentalSiteUrl);
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Failed to fully create funsite {0}.", new object[1] { fundamentalSiteUrl }));
		}
		if (companyId.CompareTo(siteSubscriptionId) != 0)
		{
			sPSite.SetUrl(new Uri(GetFundamentalSiteUrl(siteSubscriptionId)), SPUrlZone.Intranet);
		}
		foreach (SPWeb allWeb in sPSite.AllWebs)
		{
			SPODiagnosticsService.WriteTraceTag(4048587u, SPODiagnosticsCategoryNames.TenantOM, TraceSeverity.Verbose, "Setting the FunSite Web {0} as NoCrawl.", allWeb.ID);
			allWeb.NoCrawl = true;
			allWeb.Update();
			allWeb.Dispose();
		}
		return sPSite;
	}

	public void EnsureSiteFeatureUpgraded(Guid featureId)
	{
		SPFeature sPFeature = null;
		using (new SPMonitoredScope("SPTenantStore.EnsureSiteFeatureUpgraded: Fetch fun site root web and features.", TraceSeverity.High, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
		{
			SPWeb sPWeb = FundamentalSite.OpenWeb("/", 512);
			SPODiagnosticsService.WriteTraceTag(TaggingUtilities.ReserveTag(8941964u), SPODiagnosticsCategoryNames.TenantOM, TraceSeverity.Verbose, "Opened root web '{0}'.", sPWeb.Url);
		}
		using (new SPMonitoredScope("SPTenantStore.EnsureSiteFeatureUpgraded: Checking if feature needs upgrade.", TraceSeverity.High, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
		{
			try
			{
				sPFeature = FundamentalSite.Features[featureId];
				if (sPFeature == null)
				{
					SPODiagnosticsService.WriteTraceTag(TaggingUtilities.ReserveTag(8941965u), SPODiagnosticsCategoryNames.TenantOM, TraceSeverity.Medium, "Feature '{0}' is not enabled on fun site '{1}.", featureId, FundamentalSite.Url);
					return;
				}
				if (sPFeature.Version.Equals(sPFeature.Definition.Version))
				{
					SPODiagnosticsService.WriteTraceTag(TaggingUtilities.ReserveTag(8941966u), SPODiagnosticsCategoryNames.TenantOM, TraceSeverity.Medium, "Feature '{0}' is already upgraded on fun site '{1}.", featureId, FundamentalSite.Url);
					return;
				}
				if (sPFeature.Definition.Version.Equals(new Version("15.0.4.0")) && !VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU26))
				{
					SPODiagnosticsService.WriteTraceTag(TaggingUtilities.ReserveTag(8941967u), SPODiagnosticsCategoryNames.TenantOM, TraceSeverity.Medium, "Feature '{0}' is subject to be upgraded on fun site '{1}, but SPX_GU26 is disabled", featureId, FundamentalSite.Url);
					return;
				}
			}
			catch (Exception ex)
			{
				SPODiagnosticsService.WriteTraceTag(TaggingUtilities.ReserveTag(8941968u), SPODiagnosticsCategoryNames.TenantOM, TraceSeverity.Unexpected, "Failed to retrieve feature {0} on fun site {1}. Ex: {2}", featureId.ToString("D"), FundamentalSite.Url, ex);
				return;
			}
		}
		using (new SPMonitoredScope("SPTenantStore.EnsureSiteFeatureUpgraded: Upgrading feature.", TraceSeverity.High, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
		{
			SPODiagnosticsService.WriteTraceTag(TaggingUtilities.ReserveTag(8941969u), SPODiagnosticsCategoryNames.TenantOM, TraceSeverity.Medium, "Feature '{0}' is at version '{1}', definition is '{2}', upgrading feature on fun site '{3}.", featureId, sPFeature.Version, sPFeature.Definition.Version, FundamentalSite.Url);
			string text = null;
			try
			{
				IEnumerable<Exception> enumerable = sPFeature.Upgrade(force: false);
				if (enumerable == null)
				{
					return;
				}
				bool flag = sPFeature.Version.Equals(sPFeature.Definition.Version);
				foreach (Exception item in enumerable)
				{
					if (text == null)
					{
						text = ((!flag) ? string.Format(CultureInfo.InvariantCulture, "Feature upgrade incomplete for {0} {1}. Exception: ", new object[2]
						{
							sPFeature.Definition.NameAndIdString,
							sPFeature.ScopeAndLocationString
						}) : string.Format(CultureInfo.InvariantCulture, "Feature upgrade succeeded with warnings for {0} {1}. Warning: ", new object[2]
						{
							sPFeature.Definition.NameAndIdString,
							sPFeature.ScopeAndLocationString
						}));
					}
					string text2 = ((item.InnerException == null) ? item.Message : (item.Message + "  (Inner Exception: " + item.InnerException.Message + ")"));
					SPODiagnosticsService.WriteTraceTag(TaggingUtilities.ReserveTag(8941970u), SPODiagnosticsCategoryNames.TenantOM, flag ? TraceSeverity.Medium : TraceSeverity.Unexpected, text + text2);
					if (flag)
					{
						SPODiagnosticsService.WriteTraceTag(TaggingUtilities.ReserveTag(8941971u), SPODiagnosticsCategoryNames.TenantOM, TraceSeverity.Medium, text + text2);
					}
					else
					{
						SPODiagnosticsService.WriteTraceTag(TaggingUtilities.ReserveTag(8941972u), SPODiagnosticsCategoryNames.TenantOM, TraceSeverity.Unexpected, text + text2);
					}
				}
			}
			catch (Exception ex2)
			{
				SPODiagnosticsService.WriteTraceTag(TaggingUtilities.ReserveTag(8941973u), SPODiagnosticsCategoryNames.TenantOM, TraceSeverity.Unexpected, "Feature upgrade failed for {0} {1}. Ex: {2}", sPFeature.Definition.NameAndIdString, sPFeature.ScopeAndLocationString, ex2);
			}
		}
	}

	private static void OverrideCompatibilityRestriction(SPSiteCollectionAddParameters parameters)
	{
		Type type = parameters.GetType();
		PropertyInfo property = type.GetProperty("OverrideCompatibilityRestriction", BindingFlags.Instance | BindingFlags.NonPublic);
		if (property == null)
		{
			throw new InvalidOperationException("Cannot find OverrideCompatibilityRestriction property");
		}
		property.SetValue(parameters, true);
	}

	private static string GetFundamentalSiteUrl(Guid companyId)
	{
		SpoCommonHelper.ValidateGuidAgainstEmpty("companyId", companyId);
		return "http://FUNDAMENTAL_DONOTDELETE_" + companyId;
	}

	private static SPWebApplication GetDefaultWebApplicationOrThrow()
	{
		SPWebService contentService = SPWebService.ContentService;
		SPWebApplication sPWebApplication = null;
		if (contentService != null)
		{
			foreach (SPWebApplication webApplication in contentService.WebApplications)
			{
				Uri responseUri = webApplication.GetResponseUri(SPUrlZone.Default);
				if (responseUri != null && responseUri.Port == 80)
				{
					sPWebApplication = webApplication;
				}
			}
		}
		if (sPWebApplication == null)
		{
			throw new InvalidOperationException("Cannot find default web application to start site creation.");
		}
		return sPWebApplication;
	}

	private static bool GetFlightValue(string flightName, bool defaultValue = false)
	{
		FlightEntry flightEntry = cacheFlight[flightName];
		if (flightEntry != null)
		{
			if (!((DateTime.UtcNow - flightEntry.TimeStamp).TotalSeconds > (double)flightCacheTTLInSeconds))
			{
				return flightEntry.FlightValue;
			}
			cacheFlight[flightName] = null;
		}
		bool propertyFromFarm = GetPropertyFromFarm(SPFarm.Local, flightName, defaultValue);
		cacheFlight[flightName] = new FlightEntry(propertyFromFarm);
		return propertyFromFarm;
	}

	private static bool GetPropertyFromFarm(SPFarm farm, string propertyName, bool defaultValue = false)
	{
		if (farm == null || farm.Properties == null)
		{
			throw new ArgumentNullException("farm");
		}
		try
		{
			if (farm.Properties.ContainsKey(propertyName))
			{
				return (bool)farm.Properties[propertyName];
			}
			return defaultValue;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5284866u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "{0}: cannot access Properties of SPFarm.Local. Falling back to {1}... Exception: {2}", propertyName, ex.ToString(), defaultValue);
			return defaultValue;
		}
	}

	private static void SetPropertyToFarm(string propertyName, bool value)
	{
		cacheFlight[propertyName] = null;
		Action action = delegate
		{
			if (SPFarm.Local.Properties.ContainsKey(propertyName))
			{
				SPFarm.Local.Properties[propertyName] = value;
			}
			else
			{
				SPFarm.Local.Properties.Add(propertyName, value);
			}
			SPFarm.Local.Update();
		};
		try
		{
			action();
		}
		catch (SPUpdatedConcurrencyException ex)
		{
			ULS.SendTraceTag(5284867u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "{0}: concurrency exception while updating SPFarm.Local. Trying again... Exception: {1}", propertyName, ex.ToString());
			action();
		}
	}

	public void Dispose()
	{
		if (m_fundamentalSite != null)
		{
			m_fundamentalSite.Dispose();
			m_fundamentalSite = null;
		}
	}

	public static SPWebApplication GetDefaultContentWebApplicationOrThrow()
	{
		return GetDefaultWebApplicationOrThrow();
	}

	internal static string GetPropertyNameFromPropertySetIdTypeIdVersion(Guid propertySetId, Guid typeId, long version)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(typeId.ToString());
		stringBuilder.Append(":");
		stringBuilder.Append(version.ToString(CultureInfo.InvariantCulture));
		return stringBuilder.ToString();
	}

	internal static string GetPropertyNameFromTypeId(Guid typeId)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(typeId.ToString());
		stringBuilder.Append(":");
		stringBuilder.Append(DefaultVersion.ToString(CultureInfo.InvariantCulture));
		return stringBuilder.ToString();
	}

	internal string GetStackTrace()
	{
		StackTrace stackTrace = new StackTrace(1);
		StringBuilder stringBuilder = new StringBuilder();
		StackFrame[] frames = stackTrace.GetFrames();
		foreach (StackFrame stackFrame in frames)
		{
			stringBuilder.Append(" @ ");
			stringBuilder.Append(stackFrame.GetMethod().Name);
		}
		return stringBuilder.ToString();
	}

	public void AddOrUpdateProperty(string propertyName, string targetValue)
	{
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException("propertyName");
		}
		if (targetValue != null && targetValue.Length > SPWebService.ContentService.MaxTenantStoreValueLength)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, "Value cannot be longger than {0}.", new object[1] { SPWebService.ContentService.MaxTenantStoreValueLength }));
		}
		propertyName = propertyName.ToLowerInvariant();
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			RefreshFundamentalSite(force: true);
			if (FundamentalSite.RootWeb.AllProperties.ContainsKey(propertyName))
			{
				string text = (string)FundamentalSite.RootWeb.GetProperty(propertyName);
				string output = string.Format(CultureInfo.InvariantCulture, "SPTenantStore: AddOrUpdateProperty: Changing value for [propertyName={0}], [currentValue={1}], [targetValue={2}], Tenant=[{3}]", propertyName, text, targetValue, SiteSubscriptionId.ToString());
				ULS.SendTraceTag(4745415u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, output);
				FundamentalSite.RootWeb.SetProperty(propertyName, (targetValue == null) ? string.Empty : targetValue);
			}
			else
			{
				string output2 = string.Format(CultureInfo.InvariantCulture, "SPTenantStore: AddOrUpdateProperty: Adding value for [propertyName={0}] to [targetValue={1}], Tenant=[{2}]", new object[3]
				{
					propertyName,
					targetValue,
					SiteSubscriptionId.ToString()
				});
				ULS.SendTraceTag(4745416u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, output2);
				FundamentalSite.RootWeb.AddProperty(propertyName, (targetValue == null) ? string.Empty : targetValue);
			}
			FundamentalSite.RootWeb.Update();
		});
	}

	public void RemoveProperty(string propertyName)
	{
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException("propertyName");
		}
		propertyName = propertyName.ToLowerInvariant();
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			RefreshFundamentalSite(force: true);
			if (FundamentalSite.RootWeb.AllProperties.ContainsKey(propertyName))
			{
				string text = (string)FundamentalSite.RootWeb.GetProperty(propertyName);
				string output = string.Format(CultureInfo.InvariantCulture, "SPTenantStore: RemoveProperty: Removing value for [propertyName={0}], [currentValue={1}], Tenant=[{2}]", new object[3]
				{
					propertyName,
					text,
					SiteSubscriptionId.ToString()
				});
				ULS.SendTraceTag(4745417u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, output);
				FundamentalSite.RootWeb.DeleteProperty(propertyName);
				FundamentalSite.RootWeb.Update();
			}
			else
			{
				string output2 = string.Format(CultureInfo.InvariantCulture, "SPTenantStore: RemoveProperty: No existing value for [propertyName={0}], Tenant=[{1}]: doing nothing in remove", new object[2]
				{
					propertyName,
					SiteSubscriptionId.ToString()
				});
				ULS.SendTraceTag(4745418u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, output2);
			}
		});
	}

	public string GetProperty(string propertyName)
	{
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException("propertyName");
		}
		propertyName = propertyName.ToLowerInvariant();
		string result = string.Empty;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			RefreshFundamentalSite(force: false);
			if (FastReadFromTenantStore && FundamentalSite.ContentDatabase.SupportsFastReadRootWebProperties)
			{
				if (m_fundamentalSitePropertyBag == null)
				{
					m_fundamentalSitePropertyBag = FundamentalSite.GetRootWebProperties();
				}
				string empty = string.Empty;
				if (m_fundamentalSitePropertyBag.ContainsKey(propertyName))
				{
					result = (string)((MetaInfoProperty)m_fundamentalSitePropertyBag[propertyName]).Value;
				}
				else if (m_fundamentalSitePropertyBag.ContainsKey(empty = propertyName.Replace(":", "\\:")))
				{
					result = (string)((MetaInfoProperty)m_fundamentalSitePropertyBag[empty]).Value;
				}
				else
				{
					result = string.Empty;
				}
			}
			else
			{
				if (FastReadFromTenantStore)
				{
					ULS.SendTraceTag(6850210u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "FastRead is turn on while the content database does not support FastReadRootWebProperties yet. Fall back to the original mode.");
				}
				if (FundamentalSite.RootWeb.AllProperties.ContainsKey(propertyName))
				{
					string text = (string)FundamentalSite.RootWeb.GetProperty(propertyName);
					string output = string.Format(CultureInfo.InvariantCulture, "SPTenantStore: GetProperty: Getting value for [propertyName={0}], [currentValue={1}], Tenant=[{2}]", new object[3]
					{
						propertyName,
						text,
						m_siteSubscriptionId.ToString()
					});
					ULS.SendTraceTag(4745419u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, output);
					result = text;
				}
				else
				{
					string output2 = string.Format(CultureInfo.InvariantCulture, "SPTenantStore: GetProperty: No existing value for [propertyName={0}], Tenant=[{1}]", new object[2]
					{
						propertyName,
						SiteSubscriptionId.ToString()
					});
					ULS.SendTraceTag(4745420u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, output2);
					result = string.Empty;
				}
			}
		});
		return result;
	}

	public SPList TryGetList(string listName)
	{
		if (string.IsNullOrEmpty(listName))
		{
			throw new ArgumentNullException("listName");
		}
		SPListCollection lists = FundamentalSite.RootWeb.Lists;
		return lists.TryGetList(listName);
	}

	public SPList AddGenericList(string listName, string listDescription)
	{
		SPList sPList = TryGetList(listName);
		if (sPList != null)
		{
			return sPList;
		}
		Guid uniqueId = FundamentalSite.RootWeb.Lists.Add(listName, listDescription, SPListTemplateType.GenericList);
		SPListCollection lists = FundamentalSite.RootWeb.Lists;
		return lists.GetList(uniqueId, fetchMetadata: false);
	}

	public SPWorkItemCollection CreateWorkItemCollection(Guid workItemTypeId)
	{
		return new SPWorkItemCollection(FundamentalSite, workItemTypeId);
	}

	public void GetWorkItems(SPWorkItemCollection workItems, out uint pdwColCount, out uint pdwRowCount, out object pvarWorkItems)
	{
		FundamentalSite.GetWorkItems(workItems, out pdwColCount, out pdwRowCount, out pvarWorkItems);
	}

	public Guid AddWorkItem(Guid workItemId, DateTime schdDateTime, Guid gWorkItemType, Guid gWorkItemSubType, byte[] rgbBinaryPayload, string strTextPayload, Guid gProcessingId, bool useExponentialRetryBackOff)
	{
		string output = string.Format(CultureInfo.InvariantCulture, "SPTenantStore: AddWorkItem: workItemId='{0}', schdDateTime='{1}', gWorkItemType='{2}', gWorkItemSubType='{3}', strTextPayload='{4}', gProcessingId='{5}', useExponentialRetryBackOff='{6}'", workItemId.ToString(), schdDateTime.ToString(), gWorkItemType.ToString(), gWorkItemSubType.ToString(), strTextPayload, gProcessingId.ToString(), useExponentialRetryBackOff.ToString());
		ULS.SendTraceTag(4745421u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, output, "Tenant", SiteSubscriptionId);
		return FundamentalSite.AddWorkItem(workItemId, schdDateTime, gWorkItemType, gWorkItemSubType, m_fundamentalSite.RootWeb.ID, m_fundamentalSite.ID, -1, fSetWebId: false, CompanyId, Guid.Empty, -1, rgbBinaryPayload, strTextPayload, gProcessingId, useExponentialRetryBackOff);
	}

	public static Dictionary<Guid, Dictionary<string, string>> CrawlTenantMetadataInDatabase(SPContentDatabase contentDB, string[] propertiesToCrawl)
	{
		if (contentDB == null)
		{
			throw new ArgumentNullException("contentDB");
		}
		if (propertiesToCrawl == null || propertiesToCrawl.Length <= 0)
		{
			throw new ArgumentNullException("propertiesToCrawl");
		}
		Dictionary<Guid, Dictionary<string, string>> dictionary = new Dictionary<Guid, Dictionary<string, string>>();
		string propertyNameFromTypeId = GetPropertyNameFromTypeId(SPSiteSubscriptionSettingsObjectType.AdminProperties);
		string propertyNameFromTypeId2 = GetPropertyNameFromTypeId(SPSiteSubscriptionSettingsObjectType.Properties);
		int num = 0;
		SPSiteQuery sPSiteQuery = new SPSiteQuery(contentDB);
		sPSiteQuery.TemplateId = 10043;
		ULS.SendTraceTag(4813789u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "CrawlTenantMetadataInDatabase: Executing Crawl Query with PathFilter '{0}' on ContentDB '{1}'.", sPSiteQuery.PathFilter, contentDB.Name);
		SPSiteInfoCollection sPSiteInfoCollection = sPSiteQuery.Execute();
		if (sPSiteInfoCollection == null)
		{
			return dictionary;
		}
		foreach (SPSiteInfo item in sPSiteInfoCollection)
		{
			num++;
			if (item == null)
			{
				continue;
			}
			Dictionary<string, string> dictionary2 = new Dictionary<string, string>();
			Guid siteSubscriptionId = item.SiteSubscriptionId;
			Guid siteId = item.SiteId;
			try
			{
				using (SPSite sPSite = LoadSPSiteById(item.SiteId))
				{
					if (!sPSite.HostName.StartsWith("fundamental_donotdelete", StringComparison.OrdinalIgnoreCase))
					{
						continue;
					}
					string empty = string.Empty;
					Dictionary<string, object> dictionary3 = null;
					Dictionary<string, object> dictionary4 = null;
					foreach (string text in propertiesToCrawl)
					{
						empty = string.Empty;
						try
						{
							if (sPSite.RootWeb.AllProperties.ContainsKey(text))
							{
								empty = sPSite.RootWeb.GetProperty(text).ToString();
								dictionary2.Add(text, empty);
								continue;
							}
							bool flag = false;
							if (sPSite.RootWeb.AllProperties.ContainsKey(propertyNameFromTypeId))
							{
								empty = (string)sPSite.RootWeb.GetProperty(propertyNameFromTypeId);
								if (dictionary3 == null)
								{
									dictionary3 = SPSiteSubscriptionPropertyCollection.PropertiesFromXml(empty);
								}
								if (dictionary3.ContainsKey(text))
								{
									empty = dictionary3[text].ToString();
									dictionary2.Add(text, empty);
									flag = true;
								}
							}
							if (!flag && sPSite.RootWeb.AllProperties.ContainsKey(propertyNameFromTypeId2))
							{
								empty = (string)sPSite.RootWeb.GetProperty(propertyNameFromTypeId2);
								if (dictionary4 == null)
								{
									dictionary4 = SPSiteSubscriptionPropertyCollection.PropertiesFromXml(empty);
								}
								if (dictionary4.ContainsKey(text))
								{
									empty = dictionary4[text].ToString();
									dictionary2.Add(text, empty);
									flag = true;
								}
							}
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(4813790u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "CrawlTenantMetadataInDatabase: unknown exception while getting property '{0}': not returing current value '{1}' during the crawl... Exception: '{2}'", text, empty, ex.ToString());
						}
					}
					goto IL_0284;
				}
				IL_0284:
				dictionary.Add(siteSubscriptionId, dictionary2);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(4813791u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "CrawlTenantMetadataInDatabase: unknown exception while processing site with SiteId '{0}' and SiteSubscriptionId '{1}' during the crawl; not returning any properties... Exception: '{2}'", siteId.ToString(), siteSubscriptionId.ToString(), ex2.ToString());
			}
		}
		ULS.SendTraceTag(4813792u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "CrawlTenantMetadataInDatabase: Processed '{0}' results and returing '{1}' property-sets for ContentDB '{2}'.", num, dictionary.Keys.Count, contentDB.Name);
		return dictionary;
	}
}
