using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using Microsoft.SharePoint.Authentication;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.IdentityModel.OAuth2;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal sealed class SPOnlineApplicationPrincipalManager : SPApplicationAuthenticationManagementComponent, IApplicationPrincipalManager, IApplicationPrincipalCredentialsManager
{
	private SPOnlineApplicationPrincipalManagementServiceApplicationProxy m_SPOnlineApplicationPrincipalManagementServiceApplicationProxy;

	private SPOnlineApplicationPrincipalManagementServiceApplicationProxy SharePointOnlineApplicationPrincipalManagementServiceApplicationProxy
	{
		get
		{
			if (null == m_SPOnlineApplicationPrincipalManagementServiceApplicationProxy)
			{
				m_SPOnlineApplicationPrincipalManagementServiceApplicationProxy = SPOnlineApplicationPrincipalManagementServiceApplicationProxy.GetServiceApplicationProxy(base.ServiceContext);
			}
			if (null == m_SPOnlineApplicationPrincipalManagementServiceApplicationProxy)
			{
				ULS.SendTraceTag(2482693u, ULSCat.msoulscat_WSS_OnlineAppPrincipal, ULSTraceLevel.Unexpected, "A SharePoint Online App Principal service application proxy is required to complete this action.");
				throw new InvalidOperationException();
			}
			return m_SPOnlineApplicationPrincipalManagementServiceApplicationProxy;
		}
	}

	internal SPOnlineApplicationPrincipalManager(SPServiceContext serviceContext)
		: base(serviceContext)
	{
	}

	SPApplicationPrincipal IApplicationPrincipalManager.CreateApplicationPrincipal(SPApplicationPrincipalCreationParameters creationParameters)
	{
		if (creationParameters == null)
		{
			throw new ArgumentNullException("creationParameters");
		}
		try
		{
			using (new SPMonitoredScope("SPOnlineApplicationPrincipalManager.CreateApplicationPrincipal"))
			{
				using (new SPServiceContextScope(base.ServiceContext))
				{
					using ClientContext clientContext = CreateAndConfigureClientContext();
					AppPrincipalManager manager = AppPrincipalManager.GetManager(clientContext, clientContext.Web);
					ExternalAppPrincipalCreationParameters externalAppPrincipalCreationParameters = new ExternalAppPrincipalCreationParameters();
					externalAppPrincipalCreationParameters.AppIdentifier = creationParameters.ApplicationIdentifier;
					externalAppPrincipalCreationParameters.DisplayName = creationParameters.DisplayName;
					externalAppPrincipalCreationParameters.ApplicationEndpointAuthorities = creationParameters.ApplicationEndpointAuthorities;
					externalAppPrincipalCreationParameters.Credential = CreateAppPrincipalCredentialFromSPApplicationPrincipalCredential(clientContext, creationParameters.ApplicationPrincipalCredential);
					externalAppPrincipalCreationParameters.RedirectAddresses = UriListToUrlStrings(creationParameters.RedirectAddresses);
					externalAppPrincipalCreationParameters.TrustedForDelegation = creationParameters.TrustedForDelegation;
					AppPrincipal appPrincipal = manager.CreateAppPrincipal(externalAppPrincipalCreationParameters);
					clientContext.Load(appPrincipal);
					clientContext.ExecuteQuery();
					List<string> applicationPrincipalNames = new List<string>();
					List<string> applicationEndpointAuthorities = StringsToStringList(appPrincipal.EndpointAuthorities);
					List<Uri> redirectAddresses = UrlStringsToUriList(appPrincipal.RedirectAddresses);
					return new SPApplicationPrincipal(appPrincipal.NameIdentifier, appPrincipal.DisplayName, creationParameters.TrustedForDelegation, applicationEndpointAuthorities, applicationPrincipalNames, redirectAddresses);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2482656u, ULSCat.msoulscat_WSS_OnlineAppPrincipal, ULSTraceLevel.High, "Error while creating app principal AppIdentifier={0}, DisplayName={1}, Exception={2}", creationParameters.ApplicationIdentifier, creationParameters.DisplayName, ex.ToString());
			throw;
		}
	}

	SPApplicationPrincipal IApplicationPrincipalManager.LookupApplicationPrincipal(string nameIdentifier)
	{
		if (string.IsNullOrEmpty(nameIdentifier))
		{
			throw new ArgumentNullException("nameIdentifier");
		}
		try
		{
			using (new SPMonitoredScope("SPOnlineApplicationPrincipalManager.LookupApplicationPrincipal"))
			{
				using (new SPServiceContextScope(base.ServiceContext))
				{
					using ClientContext clientContext = CreateAndConfigureClientContext();
					AppPrincipalManager manager = AppPrincipalManager.GetManager(clientContext, clientContext.Web);
					AppPrincipal appPrincipal = manager.LookupAppPrincipal(AppPrincipalIdentityProvider.GetExternal(clientContext), AppPrincipalName.CreateFromNameIdentifier(clientContext, nameIdentifier));
					clientContext.Load(appPrincipal);
					clientContext.ExecuteQuery();
					if (appPrincipal.ServerObjectIsNull.HasValue && appPrincipal.ServerObjectIsNull.Value)
					{
						ULS.SendTraceTag(2482657u, ULSCat.msoulscat_WSS_OnlineAppPrincipal, ULSTraceLevel.Medium, "Server return null while looking up app principal {0}", nameIdentifier);
						return null;
					}
					List<Uri> redirectAddresses = UrlStringsToUriList(appPrincipal.RedirectAddresses);
					List<string> applicationEndpointAuthorities = StringsToStringList(appPrincipal.EndpointAuthorities);
					bool trustedForDelegation = false;
					List<string> applicationPrincipalNames = new List<string>();
					return new SPApplicationPrincipal(appPrincipal.NameIdentifier, appPrincipal.DisplayName, trustedForDelegation, applicationEndpointAuthorities, applicationPrincipalNames, redirectAddresses);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2482658u, ULSCat.msoulscat_WSS_OnlineAppPrincipal, ULSTraceLevel.High, "Error while looking up app principal {0}, Exception={1}", nameIdentifier, ex.ToString());
			throw;
		}
	}

	void IApplicationPrincipalManager.DeleteApplicationPrincipal(string nameIdentifier)
	{
		if (string.IsNullOrEmpty(nameIdentifier))
		{
			throw new ArgumentNullException("nameIdentifier");
		}
		try
		{
			using (new SPMonitoredScope("SPOnlineApplicationPrincipalManager.DeleteApplicationPrincipal"))
			{
				using (new SPServiceContextScope(base.ServiceContext))
				{
					using ClientContext clientContext = CreateAndConfigureClientContext();
					AppPrincipalManager manager = AppPrincipalManager.GetManager(clientContext, clientContext.Web);
					AppPrincipal appPrincipal = manager.LookupAppPrincipal(AppPrincipalIdentityProvider.GetExternal(clientContext), AppPrincipalName.CreateFromNameIdentifier(clientContext, nameIdentifier));
					manager.DeleteAppPrincipal(appPrincipal);
					clientContext.ExecuteQuery();
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2482659u, ULSCat.msoulscat_WSS_OnlineAppPrincipal, ULSTraceLevel.High, "Error while deleting app principal {0}, Exception={1}", nameIdentifier, ex.ToString());
			throw;
		}
	}

	SPApplicationPrincipalConfiguration IApplicationPrincipalManager.GetApplicationPrincipalConfiguration(string nameIdentifier)
	{
		if (string.IsNullOrEmpty(nameIdentifier))
		{
			throw new ArgumentNullException("nameIdentifier");
		}
		try
		{
			using (new SPMonitoredScope("SPOnlineApplicationPrincipalManager.GetApplicationPrincipalConfiguration"))
			{
				using (new SPServiceContextScope(base.ServiceContext))
				{
					using ClientContext clientContext = CreateAndConfigureClientContext();
					AppPrincipalManager manager = AppPrincipalManager.GetManager(clientContext, clientContext.Web);
					AppPrincipal appPrincipal = manager.LookupAppPrincipal(AppPrincipalIdentityProvider.GetExternal(clientContext), AppPrincipalName.CreateFromNameIdentifier(clientContext, nameIdentifier));
					ClientResult<AppPrincipalConfiguration> appPrincipalConfiguration = manager.GetAppPrincipalConfiguration(appPrincipal);
					clientContext.ExecuteQuery();
					List<string> applicationEndpointAuthorities = StringsToStringList(appPrincipalConfiguration.Value.ApplicationEndpointAuthorities);
					List<Uri> redirectAddresses = UrlStringsToUriList(appPrincipalConfiguration.Value.RedirectAddresses);
					List<string> applicationPrincipalNames = new List<string>();
					return new SPApplicationPrincipalConfiguration(appPrincipalConfiguration.Value.NameIdentifier, applicationEndpointAuthorities, applicationPrincipalNames, redirectAddresses);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2482688u, ULSCat.msoulscat_WSS_OnlineAppPrincipal, ULSTraceLevel.High, "Error while getting app principal configuration for app {0}, Exception={1}", nameIdentifier, ex.ToString());
			throw;
		}
	}

	void IApplicationPrincipalManager.SetApplicationPrincipalConfiguration(SPApplicationPrincipalConfiguration principalConfiguration)
	{
		if (principalConfiguration == null)
		{
			throw new ArgumentNullException("principalConfiguration");
		}
		try
		{
			using (new SPMonitoredScope("SPOnlineApplicationPrincipalManager.SetApplicationPrincipalConfiguration"))
			{
				using (new SPServiceContextScope(base.ServiceContext))
				{
					using ClientContext clientContext = CreateAndConfigureClientContext();
					AppPrincipalConfiguration appPrincipalConfiguration = new AppPrincipalConfiguration();
					appPrincipalConfiguration.ApplicationEndpointAuthorities = principalConfiguration.ApplicationEndpointAuthorities;
					appPrincipalConfiguration.ApplicationPrincipalNames = principalConfiguration.ApplicationPrincipalNames;
					appPrincipalConfiguration.RedirectAddresses = UriListToUrlStrings(principalConfiguration.RedirectAddresses);
					appPrincipalConfiguration.NameIdentifier = principalConfiguration.NameIdentifier;
					AppPrincipalManager manager = AppPrincipalManager.GetManager(clientContext, clientContext.Web);
					manager.SetAppPrincipalConfiguration(appPrincipalConfiguration);
					clientContext.ExecuteQuery();
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2482689u, ULSCat.msoulscat_WSS_OnlineAppPrincipal, ULSTraceLevel.High, "Error while setting app principal configuration for app {0}, Exception={1}", principalConfiguration.NameIdentifier, ex.ToString());
			throw;
		}
	}

	void IApplicationPrincipalCredentialsManager.AddApplicationPrincipalCredential(string nameIdentifier, SPApplicationPrincipalCredential credential)
	{
		if (string.IsNullOrEmpty(nameIdentifier))
		{
			throw new ArgumentNullException("nameIdentifier");
		}
		if (credential == null)
		{
			throw new ArgumentNullException("credential");
		}
		try
		{
			using (new SPMonitoredScope("SPOnlineApplicationPrincipalManager.AddApplicationPrincipalCredential"))
			{
				using (new SPServiceContextScope(base.ServiceContext))
				{
					using ClientContext clientContext = CreateAndConfigureClientContext();
					AppPrincipalManager manager = AppPrincipalManager.GetManager(clientContext, clientContext.Web);
					AppPrincipal appPrincipal = manager.LookupAppPrincipal(AppPrincipalIdentityProvider.GetExternal(clientContext), AppPrincipalName.CreateFromNameIdentifier(clientContext, nameIdentifier));
					AppPrincipalCredential credential2 = CreateAppPrincipalCredentialFromSPApplicationPrincipalCredential(clientContext, credential);
					manager.AddAppPrincipalCredential(appPrincipal, credential2);
					clientContext.ExecuteQuery();
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2482690u, ULSCat.msoulscat_WSS_OnlineAppPrincipal, ULSTraceLevel.High, "Error while adding app principal credential for app {0}, Exception={1}", nameIdentifier, ex.ToString());
			throw;
		}
	}

	IEnumerable<SPApplicationPrincipalCredentialReference> IApplicationPrincipalCredentialsManager.GetApplicationPrincipalCredentials(string nameIdentifier)
	{
		if (string.IsNullOrEmpty(nameIdentifier))
		{
			throw new ArgumentNullException("nameIdentifier");
		}
		try
		{
			using (new SPMonitoredScope("SPOnlineApplicationPrincipalManager.GetApplicationPrincipalCredentials"))
			{
				using (new SPServiceContextScope(base.ServiceContext))
				{
					using ClientContext clientContext = CreateAndConfigureClientContext();
					AppPrincipalManager manager = AppPrincipalManager.GetManager(clientContext, clientContext.Web);
					AppPrincipal appPrincipal = manager.LookupAppPrincipal(AppPrincipalIdentityProvider.GetExternal(clientContext), AppPrincipalName.CreateFromNameIdentifier(clientContext, nameIdentifier));
					IEnumerable<AppPrincipalCredentialReference> appPrincipalCredentials = manager.GetAppPrincipalCredentials(appPrincipal);
					clientContext.ExecuteQuery();
					List<SPApplicationPrincipalCredentialReference> list = new List<SPApplicationPrincipalCredentialReference>();
					foreach (AppPrincipalCredentialReference item in appPrincipalCredentials)
					{
						list.Add(new SPApplicationPrincipalCredentialReference(item.NameIdentifier, item.Id, item.NotBefore, item.NotAfter));
					}
					return list;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2482691u, ULSCat.msoulscat_WSS_OnlineAppPrincipal, ULSTraceLevel.High, "Error while getting app principal credentials for app {0}, Exception={1}", nameIdentifier, ex.ToString());
			throw;
		}
	}

	void IApplicationPrincipalCredentialsManager.DeleteApplicationPrincipalCredential(SPApplicationPrincipalCredentialReference credentialReference)
	{
		if (credentialReference == null)
		{
			throw new ArgumentNullException("credentialReference");
		}
		try
		{
			using (new SPMonitoredScope("SPOnlineApplicationPrincipalManager.DeleteApplicationPrincipalCredential"))
			{
				using (new SPServiceContextScope(base.ServiceContext))
				{
					using ClientContext clientContext = CreateAndConfigureClientContext();
					AppPrincipalCredentialReference appPrincipalCredentialReference = new AppPrincipalCredentialReference();
					appPrincipalCredentialReference.NameIdentifier = credentialReference.NameIdentifier;
					appPrincipalCredentialReference.Id = credentialReference.ID;
					appPrincipalCredentialReference.NotAfter = credentialReference.NotAfter;
					appPrincipalCredentialReference.NotBefore = credentialReference.NotBefore;
					AppPrincipalManager manager = AppPrincipalManager.GetManager(clientContext, clientContext.Web);
					manager.DeleteAppPrincipalCredential(appPrincipalCredentialReference);
					clientContext.ExecuteQuery();
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2482692u, ULSCat.msoulscat_WSS_OnlineAppPrincipal, ULSTraceLevel.High, "Error while deleting app principal credential for app {0}, Exception={1}", credentialReference.NameIdentifier, ex.ToString());
			throw;
		}
	}

	private ClientContext CreateAndConfigureClientContext()
	{
		SPIdentityContext elevatedIdentityContext = null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			elevatedIdentityContext = SPIdentityContext.Current;
		});
		ClientContext clientContext = new ClientContext(SharePointOnlineApplicationPrincipalManagementServiceApplicationProxy.OnlineTenantUri.ToString());
		clientContext.TraceCorrelationId = ULS.CorrelationGetVisibleID().ToString("D");
		clientContext.Credentials = SPOAuth2BearerCredentials.Create(elevatedIdentityContext);
		clientContext.FormDigestHandlingEnabled = false;
		clientContext.ExecutingWebRequest += delegate(object sender, WebRequestEventArgs args)
		{
			args.WebRequestExecutor.RequestHeaders.Add(HttpRequestHeader.Authorization, "Bearer");
		};
		return clientContext;
	}

	private AppPrincipalCredential CreateAppPrincipalCredentialFromSPApplicationPrincipalCredential(ClientContext ctx, SPApplicationPrincipalCredential credential)
	{
		if (credential == null)
		{
			return null;
		}
		if (credential.CredentialType == SPApplicationPrincipalCredentialType.KeyGroupIdentifier)
		{
			return AppPrincipalCredential.CreateFromKeyGroup(ctx, credential.AsKeyGroupIdentifier());
		}
		string symmetricKey = SPSecureString.ToString(credential.AsSymmetricKey());
		return AppPrincipalCredential.CreateFromSymmetricKey(ctx, symmetricKey, credential.NotBefore, credential.NotAfter);
	}

	private List<Uri> UrlStringsToUriList(IEnumerable<string> urls)
	{
		List<Uri> list = new List<Uri>();
		if (urls != null)
		{
			foreach (string url in urls)
			{
				if (!string.IsNullOrEmpty(url))
				{
					list.Add(new Uri(url));
				}
			}
		}
		return list;
	}

	private List<string> UriListToUrlStrings(IEnumerable<Uri> urls)
	{
		List<string> list = new List<string>();
		if (urls != null)
		{
			foreach (Uri url in urls)
			{
				if (url != null)
				{
					list.Add(url.OriginalString);
				}
			}
		}
		return list;
	}

	private List<string> StringsToStringList(IEnumerable<string> strs)
	{
		if (strs == null)
		{
			return new List<string>();
		}
		return strs.ToList();
	}
}
