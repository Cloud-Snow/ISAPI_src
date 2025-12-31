using System.Security;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Administration.AppDeployment.Scaffolding;

internal class SqlAzureAccount
{
	private const string targetAppid = "__SqlAzureMasterDb__";

	private string adminName;

	private string serverName;

	private bool isInitialized;

	private SecureString password;

	private static string sssProvider = "Microsoft.Office.SecureStoreService.Server.SecureStoreProvider, Microsoft.Office.SecureStoreService, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c";

	public string AdminName
	{
		get
		{
			if (!isInitialized)
			{
				Init();
			}
			return adminName;
		}
	}

	public SecureString Password
	{
		get
		{
			if (!isInitialized)
			{
				Init();
			}
			return password;
		}
	}

	public string ServerName
	{
		get
		{
			if (!isInitialized)
			{
				Init();
			}
			return serverName;
		}
	}

	private void Init()
	{
		ISecureStoreProvider secureStoreProvider = AzureAccount.CreateSecureStoreProvider(sssProvider);
		try
		{
			using SecureStoreCredentialCollection secureStoreCredentialCollection = secureStoreProvider.GetCredentials("__SqlAzureMasterDb__");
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
						if (adminName == null)
						{
							adminName = AzureAccount.GetStringFromSecureString(item.Credential);
						}
						break;
					case SecureStoreCredentialType.Password:
						if (password == null)
						{
							password = item.Credential.Copy();
						}
						break;
					case SecureStoreCredentialType.Generic:
						if (serverName == null)
						{
							serverName = AzureAccount.GetStringFromSecureString(item.Credential);
						}
						break;
					}
				}
			}
		}
		catch (SecureStoreTargetApplicationNotFoundException ex)
		{
			ULS.SendTraceTag(1835232052u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "SqlAzureAccount - Unable to get the SQL Azure account information for the tenant (target app name={0}.  Exception: {1}).", "__SqlAzureMasterDb__", ex.ToString());
		}
		catch (SecureStoreCredentialsNotFoundException ex2)
		{
			ULS.SendTraceTag(1835232053u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "SqlAzureAccount - Unable to get the SQL Azure account information for the tenant (target app name={0}.  Exception: {1}).", "__SqlAzureMasterDb__", ex2.ToString());
		}
		catch (SecureStoreException ex3)
		{
			ULS.SendTraceTag(1835232054u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "SqlAzureAccount - Unable to get the SQL Azure account information for the tenant {target app name={0}.  Exception: {1}", "__SqlAzureMasterDb__", ex3.ToString());
		}
		isInitialized = true;
	}
}
