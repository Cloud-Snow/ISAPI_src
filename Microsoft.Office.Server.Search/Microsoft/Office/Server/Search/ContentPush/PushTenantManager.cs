using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.ContentPush;

[ClientCallableType(Name = "PushTenantManager", ServerTypeId = "{098AD99C-6F30-478B-9EA7-F8C3AB3F0083}", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PushTenantManager
{
	internal static TimeSpan CertificatePollInterval = TimeSpan.FromHours(6.0);

	internal static Dictionary<string, object> DefaultServiceProperties = new Dictionary<string, object> { { "CertificatePollIntervalInSeconds", CertificatePollInterval.TotalSeconds } };

	[ClientCallable]
	public PushTenantManager()
	{
	}

	private static string GetStringProperty(SPSiteSubscriptionSettings settings, string propertyName)
	{
		if (settings.TryGetAdminProperty(propertyName, out string value))
		{
			return value;
		}
		return null;
	}

	private static Guid GetGuidProperty(SPSiteSubscriptionSettings settings, string propertyName)
	{
		try
		{
			if (settings.TryGetAdminProperty(propertyName, out Guid value))
			{
				return value;
			}
		}
		catch (InvalidCastException)
		{
			if (settings.TryGetAdminProperty(propertyName, out string value2))
			{
				return new Guid(value2);
			}
		}
		return Guid.Empty;
	}

	[ClientCallableMethod(ScriptReturnJsonObject = true, Name = "PreparePushTenant", RequiredRight = ResourceRight.None)]
	public void PreparePushTenant_Client()
	{
		using (new SPMonitoredScope("PushTenantManager.PreparePushTenant_Client"))
		{
			SPSite site = SPContext.Current.Site;
			SPServiceContext context = SPServiceContext.GetContext(site);
			PreparePushTenant(context, site.PrimaryUri.ToString(), isOmAccess: false);
		}
	}

	public void PreparePushTenant(Guid siteSubscriptionId)
	{
		PreparePushTenant(SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, new SPSiteSubscriptionIdentifier(siteSubscriptionId)), "service", isOmAccess: true);
	}

	internal void PreparePushTenant(SPServiceContext serviceContext, string invokingContext, bool isOmAccess)
	{
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(serviceContext);
		PushTenantInformation pushTenantInformation = new PushTenantInformation();
		pushTenantInformation.PushTenantId = GetGuidProperty(settings, "MS.SP.AuthRealm");
		pushTenantInformation.IndexPartitionId = serviceContext.SiteSubscriptionId;
		pushTenantInformation.PortalUrl = GetStringProperty(settings, "PortalUrl");
		pushTenantInformation.AdOU = GetStringProperty(settings, "UserAccountDirectoryPath");
		pushTenantInformation.CurrentCertificateThumbprint = null;
		PushTenantInformation pushTenantInformation2 = pushTenantInformation;
		ULS.SendTraceTag(7692569u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, "PreparePushTenant (initiated at {0}): PushTenantId={1}, IndexPartitionId={2}, PortalUrl={3}, AdOU={4}", invokingContext, pushTenantInformation2.PushTenantId, pushTenantInformation2.IndexPartitionId, pushTenantInformation2.PortalUrl, pushTenantInformation2.AdOU);
		SearchServiceApplicationProxy searchServiceApplicationProxy = (SearchServiceApplicationProxy)serviceContext.GetDefaultProxy(typeof(SearchServiceApplicationProxy));
		searchServiceApplicationProxy.PreparePushTenantInternal(pushTenantInformation2, isOmAccess);
	}

	[ClientCallableMethod(ScriptReturnJsonObject = true, Name = "GetPushServiceInfo", RequiredRight = ResourceRight.None)]
	public PushTenantServiceInfo GetPushServiceInfo_Client()
	{
		using (new SPMonitoredScope("PushTenantManager.GetPushServiceInfo_Client"))
		{
			SPSite site = SPContext.Current.Site;
			SPServiceContext context = SPServiceContext.GetContext(site);
			SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(context);
			ISearchServiceApplication proxy = SearchServiceApplicationProxy.GetProxy(context);
			PushTenantServiceInfo pushServiceInfo = proxy.GetPushServiceInfo(context.SiteSubscriptionId);
			pushServiceInfo.AuthenticationRealm = GetStringProperty(settings, "MS.SP.AuthRealm");
			pushServiceInfo.TenantId = context.SiteSubscriptionId.ToString();
			pushServiceInfo.AddServiceProperties(DefaultServiceProperties);
			pushServiceInfo.ValidUntil = DateTime.UtcNow.Add(CertificatePollInterval);
			ULS.SendTraceTag(7692570u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, "PushTenantServiceInfo for {0}: AuthenticationRealm={1}, EndpointAddress={2}", context.SiteSubscriptionId, pushServiceInfo.AuthenticationRealm, pushServiceInfo.EndpointAddress);
			return pushServiceInfo;
		}
	}
}
