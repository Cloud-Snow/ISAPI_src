using System;
using System.Security;
using System.Security.Permissions;
using Microsoft.SharePoint.AdministrationOperation;
using Microsoft.SharePoint.Metabase;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

/// <summary>Provides methods for managing the Internet Information Services (IIS) metabase.</summary>
[Obsolete("Obsoleted by the Microsoft.Web.Administration.ServerManager class.")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class SPMetabaseManager
{
	private static bool ProvisionLocally => SPAdministrationServiceUtilities.IsCurrentUserMachineAdmin();

	/// <param name="serverComment"></param>
	/// <param name="serverBindings"></param>
	/// <param name="secureBindings"></param>
	/// <param name="authenticationMethods"></param>
	/// <param name="authenticationProviders"></param>
	/// <param name="path"></param>
	/// <param name="accessFlags"></param>
	/// <param name="applicationName"></param>
	/// <param name="applicationPoolId"></param>
	/// <param name="scriptMaps"></param>
	/// <param name="sslCertificateSubjectName"></param>
	[Obsolete("Obsoleted by the Microsoft.Web.Administration.Site class.")]
	public static void ProvisionIisWebSite(string serverComment, string[] serverBindings, string[] secureBindings, int authenticationMethods, string[] authenticationProviders, string path, int accessFlags, string applicationName, string applicationPoolId, string[] scriptMaps, string sslCertificateSubjectName)
	{
		if (ProvisionLocally)
		{
			SPProvisioningAssistant.ProvisionIisWebSite(serverComment, serverBindings, secureBindings, (AuthenticationMethods)authenticationMethods, authenticationProviders, path, (Microsoft.SharePoint.Metabase.AccessFlags)accessFlags, applicationName, applicationPoolId, scriptMaps, sslCertificateSubjectName);
			return;
		}
		SPAdministrationOperation administrationOperation = SPAdministrationOperationClient.AdministrationOperation;
		administrationOperation.DoProvisionIisWebSite(serverComment, serverBindings, secureBindings, authenticationMethods, authenticationProviders, path, accessFlags, applicationName, applicationPoolId, scriptMaps, sslCertificateSubjectName);
	}

	/// <param name="serverComment"></param>
	/// <param name="removeApplicationPools"></param>
	[Obsolete("Obsoleted by the Microsoft.Web.Administration.Site class.")]
	public static void UnprovisionIisWebSite(string serverComment, bool removeApplicationPools)
	{
		if (ProvisionLocally)
		{
			SPProvisioningAssistant.UnprovisionIisWebSite(serverComment, removeApplicationPools);
			return;
		}
		SPAdministrationOperation administrationOperation = SPAdministrationOperationClient.AdministrationOperation;
		administrationOperation.DoUnprovisionIisWebSite(serverComment, removeApplicationPools);
	}

	/// <param name="name"></param>
	/// <param name="identityType"></param>
	/// <param name="userName"></param>
	/// <param name="password"></param>
	/// <param name="idleTimeout"></param>
	/// <param name="periodicRestartTime"></param>
	[Obsolete("Obsoleted by the Microsoft.Web.Administration.ApplicationPool class.")]
	public static void ProvisionIisApplicationPool(string name, int identityType, string userName, SecureString password, TimeSpan idleTimeout, TimeSpan periodicRestartTime)
	{
		if (ProvisionLocally)
		{
			SPProvisioningAssistant.ProvisionIisApplicationPool(name, (ApplicationPoolIdentityType)identityType, userName, password, idleTimeout, periodicRestartTime);
			return;
		}
		SPAdministrationOperation administrationOperation = SPAdministrationOperationClient.AdministrationOperation;
		string password2 = SPSecureString.ToString(password);
		administrationOperation.DoProvisionIisApplicationPool(name, identityType, userName, password2, idleTimeout, periodicRestartTime);
	}

	/// <param name="serverComment"></param>
	/// <param name="virtualPath"></param>
	/// <param name="name"></param>
	/// <param name="path"></param>
	/// <param name="accessFlags"></param>
	/// <param name="applicationName"></param>
	/// <param name="applicationPoolId"></param>
	/// <param name="scriptMaps"></param>
	[Obsolete("Obsoleted by the Microsoft.Web.Administration.Application class.")]
	public static void ProvisionIisVirtualDirectory(string serverComment, string virtualPath, string name, string path, int accessFlags, string applicationName, string applicationPoolId, string[] scriptMaps)
	{
		if (ProvisionLocally)
		{
			SPProvisioningAssistant.ProvisionIisVirtualDirectory(serverComment, virtualPath, name, path, (Microsoft.SharePoint.Metabase.AccessFlags)accessFlags, applicationName, applicationPoolId, scriptMaps);
			return;
		}
		SPAdministrationOperation administrationOperation = SPAdministrationOperationClient.AdministrationOperation;
		administrationOperation.DoProvisionIisVirtualDirectory(serverComment, virtualPath, name, path, accessFlags, applicationName, applicationPoolId, scriptMaps);
	}

	[Obsolete("Obsoleted by the Microsoft.Web.Administration.Application class.")]
	internal static void UnprovisionIisVirtualDirectory(string serverComment, string virtualPath, string name, bool removeApplicationPool)
	{
		if (ProvisionLocally)
		{
			SPProvisioningAssistant.UnprovisionIisVirtualDirectory(serverComment, virtualPath, name, removeApplicationPool);
			return;
		}
		SPAdministrationOperation administrationOperation = SPAdministrationOperationClient.AdministrationOperation;
		administrationOperation.DoUnprovisionIisVirtualDirectory(serverComment, virtualPath, name, removeApplicationPool);
	}

	/// <param name="serverComment"></param>
	/// <param name="virtualPath"></param>
	/// <param name="exceptions"></param>
	/// <param name="removeApplicationPools"></param>
	[Obsolete("Obsoleted by the Microsoft.Web.Administration.Application class.")]
	public static void UnprovisionAllIisVirtualDirectories(string serverComment, string virtualPath, string[] exceptions, bool removeApplicationPools)
	{
		if (ProvisionLocally)
		{
			SPProvisioningAssistant.UnprovisionAllIisVirtualDirectories(serverComment, virtualPath, exceptions, removeApplicationPools);
			return;
		}
		SPAdministrationOperation administrationOperation = SPAdministrationOperationClient.AdministrationOperation;
		administrationOperation.DoUnprovisionAllIisVirtualDirectories(serverComment, virtualPath, exceptions, removeApplicationPools);
	}
}
