using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Administration.AppDeployment.Scaffolding;

internal class HostedServicePrefix
{
	private const string targetAppid = "__HostedServicePrefix__";

	private string endpoint;

	private string name;

	private bool isInitialized;

	private static string sssProvider = "Microsoft.Office.SecureStoreService.Server.SecureStoreProvider, Microsoft.Office.SecureStoreService, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c";

	public string EndPoint
	{
		get
		{
			if (!isInitialized)
			{
				Init();
				if (string.IsNullOrWhiteSpace(endpoint))
				{
					endpoint = "https://management.core.windows.net";
				}
			}
			return endpoint;
		}
	}

	public string Name
	{
		get
		{
			if (!isInitialized)
			{
				Init();
			}
			return name;
		}
	}

	private void Init()
	{
		ISecureStoreProvider secureStoreProvider = AzureAccount.CreateSecureStoreProvider(sssProvider);
		try
		{
			using SecureStoreCredentialCollection secureStoreCredentialCollection = secureStoreProvider.GetCredentials("__HostedServicePrefix__");
			if (secureStoreCredentialCollection != null)
			{
				foreach (ISecureStoreCredential item in secureStoreCredentialCollection)
				{
					if (item == null)
					{
						continue;
					}
					switch (item.CredentialType)
					{
					case SecureStoreCredentialType.UserName:
						if (name == null)
						{
							name = AzureAccount.GetStringFromSecureString(item.Credential);
						}
						break;
					case SecureStoreCredentialType.Generic:
						if (endpoint == null)
						{
							endpoint = AzureAccount.GetStringFromSecureString(item.Credential);
							ULS.SendTraceTag(1836136052u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "HostedServicePrefix - Retrieved EndPoint from SecureStore: {0}.", endpoint);
						}
						break;
					}
				}
			}
		}
		catch (SecureStoreTargetApplicationNotFoundException ex)
		{
			ULS.SendTraceTag(1835232055u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "HostedServicePrefix - Unable to get the prefix for the target name (target app name={0}.  Exception: {1}).", "__HostedServicePrefix__", ex.ToString());
		}
		catch (SecureStoreCredentialsNotFoundException ex2)
		{
			ULS.SendTraceTag(1835232056u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "HostedServicePrefix - Unable to get the prefix for the target name (target app name={0}.  Exception: {1}).", "__HostedServicePrefix__", ex2.ToString());
		}
		catch (SecureStoreException ex3)
		{
			ULS.SendTraceTag(1835232057u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "HostedServicePrefix - Unable to get the prefix for the target name (target app name={0}.  Exception: {1}).", "__HostedServicePrefix__", ex3.ToString());
		}
		isInitialized = true;
	}
}
