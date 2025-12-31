using System;
using System.Diagnostics;
using System.Net;
using Microsoft.Office.Server.Search.Administration.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Search.ContentPush;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.IdentityModel.OAuth2;

namespace Microsoft.Office.Server.Search.ContentPush;

public class SearchContentServiceClientHelper
{
	public const string ExternalPushEndpointPropertyKey = "SearchContentService_ExternalPushEndpoint";

	public const string EndpointPropertyKey = "SearchContentService_Endpoint";

	public const string ContentFarmIdPropertyKey = "SearchContentService_ContentFarmId";

	public const string FarmIdPropertyKey = "SearchContentService_FarmId";

	public const string FlowsPropertyKey = "SearchContentService_Flows";

	public const string TestIdPropertyKey = "SearchContentService_TestId";

	public const string ServiceTenantPropertyKey = "SearchContentService_ServiceTenant";

	private const int CacheSize = 100;

	private Lazy<Microsoft.Office.Server.Search.Administration.Utilities.TimedMemoryCache<string, SearchContentServiceClientInfo>> cacheByPortalUrl = new Lazy<Microsoft.Office.Server.Search.Administration.Utilities.TimedMemoryCache<string, SearchContentServiceClientInfo>>(() => new Microsoft.Office.Server.Search.Administration.Utilities.TimedMemoryCache<string, SearchContentServiceClientInfo>(100, CacheLifeTime));

	private readonly Stopwatch stopWatch = Stopwatch.StartNew();

	private static readonly long CacheLifeTime = (long)TimeSpan.FromHours(1.0).TotalMilliseconds;

	public static ICredentials GetCredentials(string realm, string serviceTenantId)
	{
		ICredentials credentials = null;
		if ("systemtenant".Equals(serviceTenantId, StringComparison.OrdinalIgnoreCase))
		{
			using (new SPServiceContextScope(SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, new SPSiteSubscriptionIdentifier(SPSiteSubscriptionIdentifier.Default))))
			{
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					credentials = SPOAuth2BearerCredentials.Create(SPIdentityContext.SystemTenant, null, realm);
				});
			}
		}
		else
		{
			Guid result;
			SPServiceContext context = SPServiceContext.GetContext(siteSubscriptionId: (string.IsNullOrEmpty(serviceTenantId) || !Guid.TryParse(serviceTenantId, out result)) ? new SPSiteSubscriptionIdentifier(SPSiteSubscriptionIdentifier.Default) : new SPSiteSubscriptionIdentifier(result), serviceApplicationProxyGroup: SPServiceApplicationProxyGroup.Default);
			using (new SPServiceContextScope(context))
			{
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					credentials = SPOAuth2BearerCredentials.Create(null, realm);
				});
			}
		}
		return credentials;
	}

	public static ClientContext GetAppClientContext(string contextUrl)
	{
		SPServiceContext context = SPServiceContext.Current ?? SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, SPSiteSubscriptionIdentifier.Default);
		using (new SPServiceContextScope(context))
		{
			ClientContext clientContext = new ClientContext(contextUrl);
			try
			{
				ICredentials credentials = null;
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					credentials = SPOAuth2BearerCredentials.Create();
				});
				clientContext.Credentials = credentials;
				clientContext.FormDigestHandlingEnabled = false;
				clientContext.ExecutingWebRequest += delegate(object sndr, WebRequestEventArgs request)
				{
					request.WebRequestExecutor.RequestHeaders.Add(HttpRequestHeader.Authorization, "Bearer");
					request.WebRequestExecutor.WebRequest.PreAuthenticate = true;
				};
				ClientContext result = clientContext;
				clientContext = null;
				return result;
			}
			finally
			{
				clientContext?.Dispose();
			}
		}
	}

	public static SearchContentServiceClientInfo GetServiceInfoByPortalUrlCsom(string portalUrl)
	{
		SearchContentServiceClientInfo searchContentServiceClientInfo = null;
		using ClientContext clientContext = GetAppClientContext(portalUrl);
		Microsoft.SharePoint.Client.Search.ContentPush.PushTenantManager pushTenantManager = new Microsoft.SharePoint.Client.Search.ContentPush.PushTenantManager(clientContext);
		Microsoft.SharePoint.Client.Search.ContentPush.PushTenantServiceInfo pushServiceInfo = pushTenantManager.GetPushServiceInfo();
		pushServiceInfo.Retrieve("AuthenticationRealm");
		pushServiceInfo.Retrieve("TenantId");
		pushServiceInfo.Retrieve("EndpointAddress");
		pushServiceInfo.Retrieve("ValidContentEncryptionCertificates");
		pushServiceInfo.Retrieve("ServiceProperties");
		pushServiceInfo.Retrieve("ValidUntil");
		clientContext.ExecuteQuery();
		return new SearchContentServiceClientInfo(pushServiceInfo);
	}

	public SearchContentServiceClientInfo GetServiceInfoByPortalUrl(string portalUrl)
	{
		Microsoft.Office.Server.Search.Administration.Utilities.TimedMemoryCache<string, SearchContentServiceClientInfo> value = cacheByPortalUrl.Value;
		Microsoft.Office.Server.Search.Administration.Utilities.CacheEntry<string, SearchContentServiceClientInfo> cacheEntry = value.Get(portalUrl, stopWatch.ElapsedMilliseconds);
		if (cacheEntry == null)
		{
			SearchContentServiceClientInfo serviceInfoByPortalUrlCsom = GetServiceInfoByPortalUrlCsom(portalUrl);
			cacheEntry = value.Update(portalUrl, serviceInfoByPortalUrlCsom, stopWatch.ElapsedMilliseconds);
		}
		return cacheEntry.Value;
	}
}
