using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Administration.AppDeployment.Scaffolding;

internal class AzureStorageAccount
{
	private const string targetAppid = "__AzureCommonStorageAccount__";

	private string accountName;

	private string accountKey;

	private bool isInitialized;

	private static string sssProvider = "Microsoft.Office.SecureStoreService.Server.SecureStoreProvider, Microsoft.Office.SecureStoreService, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c";

	public string AccountName
	{
		get
		{
			if (!isInitialized)
			{
				Init();
			}
			return accountName;
		}
	}

	public string Key
	{
		get
		{
			if (!isInitialized)
			{
				Init();
			}
			return accountKey;
		}
	}

	private void Init()
	{
		ISecureStoreProvider secureStoreProvider = AzureAccount.CreateSecureStoreProvider(sssProvider);
		try
		{
			using SecureStoreCredentialCollection secureStoreCredentialCollection = secureStoreProvider.GetCredentials("__AzureCommonStorageAccount__");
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
						if (accountName == null)
						{
							accountName = AzureAccount.GetStringFromSecureString(item.Credential);
						}
						break;
					case SecureStoreCredentialType.Password:
						if (accountKey == null)
						{
							accountKey = AzureAccount.GetStringFromSecureString(item.Credential);
						}
						break;
					}
				}
			}
		}
		catch (SecureStoreTargetApplicationNotFoundException ex)
		{
			ULS.SendTraceTag(1835232049u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "AzureStorageAccount - Unable to get the Azure storage account information for the tenant (target app name={0}.  Exception: {1}).", "__AzureCommonStorageAccount__", ex.ToString());
		}
		catch (SecureStoreCredentialsNotFoundException ex2)
		{
			ULS.SendTraceTag(1835232050u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "AzureStorageAccount - Unable to get the Azure storage account information for the tenant (target app name={0}.  Exception: {1}).", "__AzureCommonStorageAccount__", ex2.ToString());
		}
		catch (SecureStoreException ex3)
		{
			ULS.SendTraceTag(1835232051u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "AzureStorageAccount - Unable to get the Azure storage account information for the tenant (target app name={0}.  Exception: {1})", "__AzureCommonStorageAccount__", ex3.ToString());
		}
		isInitialized = true;
	}
}
