using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.UserCode;

namespace Microsoft.SharePoint;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SPClaimsOperationContext
{
	private Guid m_WebApplicationId;

	private SPUrlZone? m_UrlZone;

	private Guid m_SiteId;

	private Uri m_ContextUri;

	private SPClaimsOperationSource m_Source;

	private Guid? m_SiteSubscriptionId;

	public static SPClaimsOperationContext Current
	{
		get
		{
			SPClaimsOperationContext result = null;
			SPClaimsOperationContextScope current = SPClaimsOperationContextScope.Current;
			if (current != null)
			{
				result = current.Context;
			}
			return result;
		}
	}

	public Uri Uri
	{
		get
		{
			Uri result = null;
			if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
			{
				if (null != m_ContextUri)
				{
					result = m_ContextUri;
				}
				else if (Guid.Empty != m_SiteId && m_UrlZone.HasValue)
				{
					try
					{
						using SPSite sPSite = new SPSite(m_SiteId, m_UrlZone.Value);
						m_ContextUri = new Uri(sPSite.Url);
						result = m_ContextUri;
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(8446856u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Trying to get SPSite failed with exception. Exception: '{0}'.", ex);
						m_ContextUri = null;
						result = null;
					}
				}
			}
			else
			{
				result = GetUri();
			}
			return result;
		}
	}

	public SPClaimsOperationSource Source
	{
		get
		{
			SPClaimsOperationSource sPClaimsOperationSource = SPClaimsOperationSource.None;
			if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
			{
				LogTraceTag(TaggingUtilities.ReserveTag(8446857u), TraceSeverity.Unexpected, "Calling Source property which is non-functional without flight. FlightId: '{0}'.", ExpFeatureId.UseEnhancedClaimsOperationContext);
				return SPClaimsOperationSource.None;
			}
			return m_Source;
		}
	}

	public bool SourceIncludesSiteSubscriptionInformation
	{
		get
		{
			bool flag = false;
			if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
			{
				LogTraceTag(TaggingUtilities.ReserveTag(8446858u), TraceSeverity.Unexpected, "Calling SourceIncludesSiteSubscriptionInformation property which is non-functional without flight. FlightId: '{0}'.", ExpFeatureId.UseEnhancedClaimsOperationContext);
				return false;
			}
			if (SPClaimsOperationSource.SiteSubscription == Source)
			{
				return true;
			}
			if (SPClaimsOperationSource.SiteWithSiteSubscription == Source)
			{
				return true;
			}
			return false;
		}
	}

	public Guid? SiteSubscriptionId
	{
		get
		{
			Guid? guid = null;
			if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
			{
				LogTraceTag(TaggingUtilities.ReserveTag(8446859u), TraceSeverity.Unexpected, "Calling SiteSubscriptionId property which is non-functional without flight. FlightId: '{0}'.", ExpFeatureId.UseEnhancedClaimsOperationContext);
				return null;
			}
			return m_SiteSubscriptionId;
		}
	}

	public SPSiteSubscription SiteSubscription
	{
		get
		{
			SPSiteSubscription sPSiteSubscription = null;
			if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
			{
				LogTraceTag(TaggingUtilities.ReserveTag(8446860u), TraceSeverity.Unexpected, "Calling SiteSubscription property which is non-functional without flight. FlightId: '{0}'.", ExpFeatureId.UseEnhancedClaimsOperationContext);
				return null;
			}
			if (null == SPFarm.Local)
			{
				LogTraceTag(TaggingUtilities.ReserveTag(8446861u), TraceSeverity.Unexpected, "Calling SiteSubscription property but SPFarm.Local is null.");
				return null;
			}
			if (SPFarm.Local.SiteSubscriptions == null)
			{
				LogTraceTag(TaggingUtilities.ReserveTag(8446862u), TraceSeverity.Unexpected, "Calling SiteSubscription property but SPFarm.Local.SiteSubscription is null.");
				return null;
			}
			if (!SourceIncludesSiteSubscriptionInformation)
			{
				LogTraceTag(TaggingUtilities.ReserveTag(8446863u), TraceSeverity.Verbose, "Calling SiteSubscription property but Source doesn't include SiteSubscription data. Source: '{0}'.", Source);
				return null;
			}
			if (!SiteSubscriptionId.HasValue)
			{
				LogTraceTag(TaggingUtilities.ReserveTag(8446864u), TraceSeverity.Unexpected, "The Source property implies we should have a SiteSubscription value but we don't. Source: '{0}'.", Source);
				return null;
			}
			if (SPFarm.Local.SiteSubscriptions[SiteSubscriptionId.Value] == null)
			{
				LogTraceTag(TaggingUtilities.ReserveTag(8446865u), TraceSeverity.Unexpected, "The SiteSubscriptionId value has not match in this SPFarm. Source: '{0}', SiteSubscriptionId: '{1}'.", Source, SiteSubscriptionId);
				return null;
			}
			return SPFarm.Local.SiteSubscriptions[SiteSubscriptionId.Value];
		}
	}

	private SPClaimsOperationContext()
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446850u), TraceSeverity.Unexpected, "Calling SPClaimsOperationContext() constructor when UseEnhancedClaimsOperationContext is enabled which is not allowed.");
			throw new InvalidOperationException();
		}
	}

	private SPClaimsOperationContext(SPSite site)
	{
		if (site == null)
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446851u), TraceSeverity.Unexpected, "The site is null.");
			throw new ArgumentNullException("site");
		}
		m_WebApplicationId = site.WebApplication.Id;
		m_SiteId = site.ID;
		m_UrlZone = site.Zone;
		m_ContextUri = site.PrimaryUri;
		if (site.SiteSubscription != null)
		{
			m_Source = SPClaimsOperationSource.SiteWithSiteSubscription;
			m_SiteSubscriptionId = site.SiteSubscription.Id;
		}
		else
		{
			m_Source = SPClaimsOperationSource.SiteWithoutSiteSubscription;
			m_SiteSubscriptionId = null;
		}
	}

	private SPClaimsOperationContext(SPWebApplication webApplication, SPUrlZone urlZone)
	{
		if (null == webApplication)
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446852u), TraceSeverity.Unexpected, "The webApplication is null.");
			throw new ArgumentNullException("webApplication");
		}
		m_WebApplicationId = webApplication.Id;
		m_SiteId = Guid.Empty;
		m_UrlZone = urlZone;
		m_Source = SPClaimsOperationSource.WebApplication;
		m_SiteSubscriptionId = null;
	}

	private SPClaimsOperationContext(SPWebApplication webApplication, SPUrlZone urlZone, ISPSiteLookupInfo hostHeaderSiteInfo)
	{
		if (null == webApplication)
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446853u), TraceSeverity.Unexpected, "The webApplication is null.");
			throw new ArgumentNullException("webApplication");
		}
		if (hostHeaderSiteInfo == null)
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446854u), TraceSeverity.Unexpected, "The hostHeaderSiteInfo is null.");
			throw new ArgumentNullException("hostHeaderSiteInfo");
		}
		m_WebApplicationId = webApplication.Id;
		m_UrlZone = urlZone;
		m_SiteId = hostHeaderSiteInfo.SiteId;
		m_Source = SPClaimsOperationSource.SiteWithSiteSubscription;
		m_SiteSubscriptionId = hostHeaderSiteInfo.SiteSubscriptionId;
	}

	private SPClaimsOperationContext(Guid webApplicationId, SPUrlZone urlZone)
	{
		if (Guid.Empty == webApplicationId)
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446855u), TraceSeverity.Unexpected, "The webApplicationId is null.");
			throw new ArgumentOutOfRangeException("webApplicationId");
		}
		m_WebApplicationId = webApplicationId;
		m_UrlZone = urlZone;
		m_SiteId = Guid.Empty;
		m_Source = SPClaimsOperationSource.WebApplication;
		m_SiteSubscriptionId = null;
	}

	private SPClaimsOperationContext(SPSiteSubscription siteSubscription)
	{
		m_WebApplicationId = Guid.Empty;
		m_UrlZone = null;
		m_SiteId = Guid.Empty;
		m_Source = SPClaimsOperationSource.SiteSubscription;
		m_SiteSubscriptionId = (m_SiteSubscriptionId = siteSubscription.Id);
	}

	internal static SPClaimsOperationContext Create(Guid webApplicationId, Guid siteId, SPUrlZone urlZone)
	{
		SPClaimsOperationContext sPClaimsOperationContext = null;
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
		{
			sPClaimsOperationContext = ((!(Guid.Empty == siteId)) ? CreateFromSiteId(siteId, urlZone) : CreateFromWebApplicationId(webApplicationId, urlZone));
		}
		else
		{
			sPClaimsOperationContext = new SPClaimsOperationContext();
			sPClaimsOperationContext.m_WebApplicationId = webApplicationId;
			sPClaimsOperationContext.m_SiteId = siteId;
			sPClaimsOperationContext.m_UrlZone = urlZone;
		}
		return sPClaimsOperationContext;
	}

	internal static SPClaimsOperationContext Create(Uri contextUri)
	{
		if (null == contextUri)
		{
			throw new ArgumentNullException("contextUri");
		}
		if (!contextUri.IsAbsoluteUri)
		{
			throw new ArgumentException(null, "contextUri");
		}
		SPClaimsOperationContext sPClaimsOperationContext = null;
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
		{
			sPClaimsOperationContext = new SPClaimsOperationContext();
			sPClaimsOperationContext.m_ContextUri = contextUri;
		}
		else
		{
			sPClaimsOperationContext = CreateFromUri(contextUri);
		}
		return sPClaimsOperationContext;
	}

	internal static SPClaimsOperationContext Create(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		SPClaimsOperationContext sPClaimsOperationContext = null;
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
		{
			sPClaimsOperationContext = new SPClaimsOperationContext();
			sPClaimsOperationContext.m_WebApplicationId = site.WebApplication.Id;
			sPClaimsOperationContext.m_SiteId = site.ID;
			sPClaimsOperationContext.m_UrlZone = site.Zone;
			sPClaimsOperationContext.m_ContextUri = site.PrimaryUri;
		}
		else
		{
			sPClaimsOperationContext = CreateFromSite(site);
		}
		return sPClaimsOperationContext;
	}

	private static void RunWithElevatedPrivilegesInSandbox(SPSecurity.CodeToRunElevated codeToRun)
	{
		bool flag = false;
		if (SPProxyThreadEnabler.InProxyCall)
		{
			SPSecurity.RunWithElevatedPrivileges(codeToRun);
		}
		else
		{
			codeToRun();
		}
	}

	private static bool TryToCreateFromSite(SPSite site, out SPClaimsOperationContext context)
	{
		bool flag = false;
		context = null;
		if (site == null)
		{
			flag = false;
			context = null;
		}
		else
		{
			try
			{
				context = new SPClaimsOperationContext(site);
				flag = true;
			}
			catch (Exception)
			{
				flag = false;
				context = null;
			}
		}
		return flag;
	}

	private static bool TryToCreateFromSiteUri(Uri contextUri, out SPClaimsOperationContext context)
	{
		bool result = false;
		context = null;
		if (null == contextUri)
		{
			result = false;
			context = null;
		}
		if (!contextUri.IsAbsoluteUri)
		{
			result = false;
			context = null;
		}
		else
		{
			SPClaimsOperationContext item = null;
			try
			{
				RunWithElevatedPrivilegesInSandbox(delegate
				{
					using SPSite site = new SPSite(contextUri.OriginalString, SPUserToken.SystemAccount);
					if (!TryToCreateFromSite(site, out item))
					{
						result = false;
						item = null;
					}
					else
					{
						result = true;
						item.m_ContextUri = contextUri;
					}
				});
				context = item;
			}
			catch (Exception)
			{
				result = false;
				context = null;
			}
		}
		return result;
	}

	private static bool TryToCreateFromWebAppUri(Uri contextUri, out SPClaimsOperationContext context)
	{
		bool result = false;
		context = null;
		if (null == contextUri)
		{
			result = false;
			context = null;
		}
		if (!contextUri.IsAbsoluteUri)
		{
			result = false;
			context = null;
		}
		else
		{
			try
			{
				SPWebApplication sPWebApplication = null;
				SPAlternateUrl alternateUrl = null;
				ISPSiteLookupInfo hostHeaderSiteInfo = null;
				bool lookupRequiredContext = false;
				sPWebApplication = SPWebApplication.Lookup(SPFarm.Local, contextUri, fallbackToHttpContext: false, out alternateUrl, out hostHeaderSiteInfo, out lookupRequiredContext);
				if (null != sPWebApplication && hostHeaderSiteInfo != null)
				{
					context = new SPClaimsOperationContext(sPWebApplication, SPSiteCache.LookupZoneForHostHeaderSite(contextUri, SPFarm.Local), hostHeaderSiteInfo);
					context.m_ContextUri = contextUri;
					result = true;
				}
				else if (null != sPWebApplication && alternateUrl != null)
				{
					context = new SPClaimsOperationContext(sPWebApplication, alternateUrl.UrlZone);
					context.m_ContextUri = contextUri;
					result = true;
				}
			}
			catch (Exception)
			{
				result = false;
				context = null;
			}
		}
		return result;
	}

	internal static SPClaimsOperationContext CreateFromSiteId(Guid siteId, SPUrlZone urlZone)
	{
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446866u), TraceSeverity.Unexpected, "Calling CreateFromSiteId which is non-functional without flight. FlightId: '{0}'.", ExpFeatureId.UseEnhancedClaimsOperationContext);
			return null;
		}
		if (Guid.Empty == siteId)
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446867u), TraceSeverity.Unexpected, "The siteId is the empty guid.");
			return null;
		}
		SPClaimsOperationContext result = null;
		try
		{
			RunWithElevatedPrivilegesInSandbox(delegate
			{
				using SPSite site = new SPSite(siteId, urlZone, SPUserToken.SystemAccount);
				if (!TryToCreateFromSite(site, out result))
				{
					LogTraceTag(TaggingUtilities.ReserveTag(8446868u), TraceSeverity.Unexpected, "Failed to create claims operation context from site id. SiteId: '{0}', SPUrlZone: '{1}'.", siteId, urlZone);
				}
				else
				{
					LogTraceTag(TaggingUtilities.ReserveTag(8446869u), TraceSeverity.Medium, "Created claims operation context from site id. SiteId: '{0}', SPUrlZone: '{1}', Source: '{2}'.", siteId, urlZone, result.m_Source);
				}
			});
		}
		catch (Exception ex)
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446870u), TraceSeverity.Unexpected, "Exception loading the site from the site id. SiteId: '{0}', SPUrlZone: '{1}', Exception: '{2}'.", siteId, urlZone, ex);
			result = null;
		}
		return result;
	}

	internal static SPClaimsOperationContext CreateFromWebApplicationId(Guid webApplicationId, SPUrlZone urlZone)
	{
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446871u), TraceSeverity.Unexpected, "Calling CreateFromWebApplicationId which is non-functional without flight. FlightId: '{0}'.", ExpFeatureId.UseEnhancedClaimsOperationContext);
			return null;
		}
		if (Guid.Empty == webApplicationId)
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446872u), TraceSeverity.Unexpected, "The webApplicationId is the empty guid.");
			return null;
		}
		SPClaimsOperationContext sPClaimsOperationContext = new SPClaimsOperationContext(webApplicationId, urlZone);
		LogTraceTag(TaggingUtilities.ReserveTag(8446873u), TraceSeverity.Medium, "Created claims operation context from site id. WebApplicationId: '{0}', SPUrlZone: '{1}', Source: '{2}'.", webApplicationId, urlZone, sPClaimsOperationContext.m_Source);
		return sPClaimsOperationContext;
	}

	public static SPClaimsOperationContext CreateFromSite(SPSite site)
	{
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446874u), TraceSeverity.Unexpected, "Calling CreateFromSite which is non-functional without flight. FlightId: '{0}'.", ExpFeatureId.UseEnhancedClaimsOperationContext);
			return null;
		}
		if (site == null)
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446875u), TraceSeverity.Unexpected, "The site is null.");
			return null;
		}
		SPClaimsOperationContext context = null;
		if (!TryToCreateFromSite(site, out context))
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446876u), TraceSeverity.Unexpected, "Failed to created claims operation context from site object. SPSite: '{0}'.", site.ID);
		}
		else
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446877u), TraceSeverity.Medium, "Created claims operation context from site object. SPSite: '{0}', Source: '{1}'.", site.ID, context.m_Source);
		}
		return context;
	}

	internal static SPClaimsOperationContext CreateFromUri(Uri contextUri)
	{
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446878u), TraceSeverity.Unexpected, "Calling CreateFromUri which is non-functional without flight. FlightId: '{0}'.", ExpFeatureId.UseEnhancedClaimsOperationContext);
			return null;
		}
		if (null == contextUri)
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446879u), TraceSeverity.Unexpected, "The contextUri is null.");
			throw new ArgumentNullException("contextUri");
		}
		if (!contextUri.IsAbsoluteUri)
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446880u), TraceSeverity.Unexpected, "The contextUri is not absolute.");
			throw new ArgumentException(null, "contextUri");
		}
		SPClaimsOperationContext context = null;
		if (TryToCreateFromSiteUri(contextUri, out context))
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446881u), TraceSeverity.Medium, "Created claims operation context from uri. ContextUri: '{0}', Source: '{1}'.", contextUri, context.m_Source);
		}
		else if (TryToCreateFromWebAppUri(contextUri, out context))
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446882u), TraceSeverity.Medium, "Created claims operation context from uri. ContextUri: '{0}', Source: '{1}'.", contextUri, context.m_Source);
		}
		else
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446883u), TraceSeverity.Unexpected, "Uri is not a scope we recognize so retuning null. ContextUri: '{0}'.", contextUri);
			context = null;
		}
		return context;
	}

	public static SPClaimsOperationContext CreateFromSiteSubscriptionId(Guid siteSubscriptionId)
	{
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446912u), TraceSeverity.Unexpected, "Calling CreateFromSiteSubscriptionId which is non-functional without flight. FlightId: '{0}'.", ExpFeatureId.UseEnhancedClaimsOperationContext);
			return null;
		}
		if (Guid.Empty == siteSubscriptionId)
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446913u), TraceSeverity.Unexpected, "The siteSubscriptionId is the empty guid.");
			return null;
		}
		SPClaimsOperationContext sPClaimsOperationContext = null;
		try
		{
			SPSiteSubscription sPSiteSubscription = SPFarm.Local.SiteSubscriptions[siteSubscriptionId];
			if (sPSiteSubscription == null)
			{
				LogTraceTag(TaggingUtilities.ReserveTag(8446914u), TraceSeverity.Unexpected, "Trying to get SPSiteSubScription returning null. SiteSubscriptionId: '{0}'.", siteSubscriptionId);
				sPClaimsOperationContext = null;
			}
			else
			{
				sPClaimsOperationContext = new SPClaimsOperationContext(sPSiteSubscription);
				LogTraceTag(TaggingUtilities.ReserveTag(8446915u), TraceSeverity.Medium, "Created claims operation context from SPSiteSubScription. SiteSubscriptionId: '{0}', Source: '{1}'.", siteSubscriptionId, sPClaimsOperationContext.m_Source);
			}
		}
		catch (Exception ex)
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446916u), TraceSeverity.Unexpected, "Trying to get SPSiteSubScription failed with exception. SiteSubscriptionId: '{0}', Exception: '{1}'.", siteSubscriptionId, ex);
			sPClaimsOperationContext = null;
		}
		return sPClaimsOperationContext;
	}

	private Uri GetUri()
	{
		Uri result = null;
		if (null != m_ContextUri)
		{
			result = m_ContextUri;
		}
		else if (Guid.Empty != m_SiteId)
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446917u), TraceSeverity.Unexpected, "Somehow got into a sate where the site id is present but the context uri is not. SiteId: '{0}'.", m_SiteId);
			try
			{
				RunWithElevatedPrivilegesInSandbox(delegate
				{
					using SPSite sPSite = new SPSite(m_SiteId, m_UrlZone.Value, SPUserToken.SystemAccount);
					m_ContextUri = new Uri(sPSite.Url);
					result = m_ContextUri;
				});
			}
			catch (Exception ex)
			{
				LogTraceTag(TaggingUtilities.ReserveTag(8446918u), TraceSeverity.Unexpected, "Trying to get SPSite failed with exception. SiteId: '{0}', Exception: '{1}'.", m_SiteId, ex);
				m_ContextUri = null;
				result = null;
			}
		}
		return result;
	}

	internal SPWebApplication GetWebApplication()
	{
		SPWebApplication result = null;
		if (Guid.Empty != m_WebApplicationId)
		{
			result = SPConfigurationDatabase.Local.GetObject(m_WebApplicationId) as SPWebApplication;
		}
		else if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
		{
			ULS.SendTraceTag(8446919u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Trying to get web application when none was specified.");
		}
		else
		{
			LogTraceTag(TaggingUtilities.ReserveTag(8446920u), TraceSeverity.Medium, "Trying to get web application when none was specified.");
		}
		return result;
	}

	public override string ToString()
	{
		string text = null;
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedClaimsOperationContext))
		{
			return string.Format(CultureInfo.InvariantCulture, "WebApplicationId: {0} SiteId: {1} UrlZone: {2} ContextUri: {3}", m_WebApplicationId, m_SiteId, m_UrlZone, (null != m_ContextUri) ? m_ContextUri.ToString() : string.Empty);
		}
		return string.Format(CultureInfo.InvariantCulture, "Source: {0}, SiteSubscriptionId: {1}, WebApplicationId: {2}, SiteId: {3}, UrlZone: {4}, ContextUri: {5}.", m_Source, m_SiteSubscriptionId.HasValue ? m_SiteSubscriptionId.Value.ToString() : "null", m_WebApplicationId, m_SiteId, m_UrlZone, (null != m_ContextUri) ? m_ContextUri.ToString() : string.Empty);
	}

	internal static void LogTraceTag(uint tag, TraceSeverity severity, string message, params object[] values)
	{
		ULS.SendTraceTag(tag, ULSCat.msoulscat_WSS_ClaimsAuthentication, SPDiagnosticsService.TraceSeverityToULSTraceSeverity(severity), message, values);
	}
}
