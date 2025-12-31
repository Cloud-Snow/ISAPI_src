using System;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.AdministrationOperation;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents an instance of a Windows SharePoint Services Web service running on a particular server.</summary>
[Guid("0244D4D3-80D6-4b31-B576-9AD89C58E083")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPWebServiceInstance : SPServiceInstance
{
	[Persisted]
	private bool m_DisableLocalHttpThrottling;

	public bool DisableLocalHttpThrottling
	{
		get
		{
			return m_DisableLocalHttpThrottling;
		}
		set
		{
			m_DisableLocalHttpThrottling = value;
		}
	}

	/// <summary>Gets the display name that is used to describe the object type in the administrative user interface.</summary>
	/// <returns>A string that contains the display name.</returns>
	public override string TypeName
	{
		get
		{
			if (base.Name == SPConstants.AdminObjectName)
			{
				return SPResource.GetString("CentralAdministrationDisplayName");
			}
			return SPResource.GetString("WssServiceInstanceTypeName");
		}
	}

	/// <summary>Gets the current Web service instance that is running on the current server.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPWebServiceInstance" /> object that represents the current Web service instance.</returns>
	public static SPWebServiceInstance LocalContent
	{
		get
		{
			SPServer local = SPServer.Local;
			if (local == null)
			{
				return null;
			}
			return local.ServiceInstances.GetValue<SPWebServiceInstance>();
		}
	}

	/// <summary>Gets the current Central Administratiion Web service instance that is running on the current server.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPWebServiceInstance" /> object that represents the current Central Administration Web service instance.</returns>
	public static SPWebServiceInstance LocalAdministration
	{
		get
		{
			SPServer local = SPServer.Local;
			if (local == null)
			{
				return null;
			}
			return local.ServiceInstances.GetValue<SPWebServiceInstance>(SPConstants.AdminObjectName);
		}
	}

	/// <summary>Reserved for internal use only.</summary>
	public SPWebServiceInstance()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPWebServiceInstance" /> class based on the specified display name, server, and Web service.</summary>
	/// <param name="name">A string that contains the display name of the new instance.</param>
	/// <param name="server">An <see cref="T:Microsoft.SharePoint.Administration.SPServer" /> object that represents the physical server.</param>
	/// <param name="service">An <see cref="T:Microsoft.SharePoint.Administration.SPWebService" /> object that represents the Web service.</param>
	public SPWebServiceInstance(string name, SPServer server, SPWebService service)
		: base(name, server, service)
	{
	}

	/// <summary>Adds all of the application pools that are necessary for the Web service to function on the server.</summary>
	public override void Provision()
	{
		SPObjectStatus status = base.Status;
		base.Status = SPObjectStatus.Provisioning;
		Update();
		try
		{
			ConfigureMsipc();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6112155u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "Error when configure MSIPCExtension.DLL. Ignore it. Exception is: {0}", new object[1] { ex.ToString() }));
		}
		try
		{
			string versionedGenericSetupPath = SPUtility.GetVersionedGenericSetupPath(string.Empty, 15);
			if (SPAdministrationServiceUtilities.IsCurrentUserMachineAdmin())
			{
				SPApplicationHostConfiguration.EnsureGlobalConfiguration(versionedGenericSetupPath);
			}
			else
			{
				SPAdministrationOperation administrationOperation = SPAdministrationOperationClient.AdministrationOperation;
				if (!administrationOperation.DoIisGlobalConfiguration(versionedGenericSetupPath))
				{
					throw new InvalidOperationException();
				}
			}
			foreach (SPApplicationPool applicationPool in (base.Service as SPWebService).ApplicationPools)
			{
				applicationPool.Provision();
			}
			foreach (SPWebApplication webApplication in (base.Service as SPWebService).WebApplications)
			{
				webApplication.Provision();
			}
			SPSolution.DeployGlobalWfeSolutions(base.Farm);
			base.Provision();
		}
		catch
		{
			base.Status = status;
			Update();
			throw;
		}
	}

	/// <summary>Removes all remnants of the Web service from the server.</summary>
	public override void Unprovision()
	{
		base.Status = SPObjectStatus.Unprovisioning;
		Update();
		foreach (SPWebApplication webApplication in (base.Service as SPWebService).WebApplications)
		{
			webApplication.Unprovision();
		}
		base.Unprovision();
	}

	public override bool ShouldProvision(SPServerRole serverRole)
	{
		if (base.Name == SPConstants.AdminObjectName)
		{
			return false;
		}
		if (SPServerRole.SingleServerFarm != serverRole && SPServerRole.Application != serverRole && SPServerRole.WebFrontEnd != serverRole && SPServerRole.DistributedCache != serverRole)
		{
			return SPServerRole.Custom == serverRole;
		}
		return true;
	}

	private void ConfigureMsipc()
	{
		string localMachineRegistryValue = Microsoft.SharePoint.Utilities.SPUtilityInternal.GetLocalMachineRegistryValue("SOFTWARE\\Microsoft\\MSIPC\\CurrentVersion", "InstallLocation", "C:\\Program Files\\Active Directory Rights Management Services Client 2.0\\");
		string environmentType;
		string environmentSubtype;
		int networkId;
		int farmId;
		if (!Directory.Exists(localMachineRegistryValue))
		{
			ULS.SendTraceTag(6112156u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Cannot find MSIPC installation folder: " + localMachineRegistryValue);
		}
		else if (SPUtility.TryGetGridInformation(SPFarm.Local, out environmentType, out environmentSubtype, out networkId, out farmId))
		{
			bool flag = string.Equals(environmentType, "DataCenter", StringComparison.OrdinalIgnoreCase) && (string.Equals(environmentSubtype, "ProdBubble", StringComparison.OrdinalIgnoreCase) || string.Equals(environmentSubtype, "Prod", StringComparison.OrdinalIgnoreCase));
			bool flag2 = string.Equals(environmentType, "DataCenter", StringComparison.OrdinalIgnoreCase) && string.Equals(environmentSubtype, "EDog", StringComparison.OrdinalIgnoreCase);
			if (!flag && !flag2)
			{
				ULS.SendTraceTag(6112157u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "No need to configure MSIPCExtension.DLL - target environment: {0}, target environment subtype: {1} ", new object[2] { environmentType, environmentSubtype }));
				return;
			}
			string text = Path.Combine(localMachineRegistryValue, "msipcextension.dll");
			string text2 = (flag2 ? Path.Combine(localMachineRegistryValue, "msipcextension.dll.edog") : Path.Combine(localMachineRegistryValue, "msipcextension.dll.prod"));
			ULS.SendTraceTag(6112158u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Trying to copy {0} to {1}", new object[2] { text2, text }));
			CopyFile(text2, text);
			ULS.SendTraceTag(6112159u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Successfully copied {0} to {1}", new object[2] { text2, text }));
		}
		else
		{
			ULS.SendTraceTag(6112160u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Failed to get grid information (target environment). Do not configure MSIPCExtension.DLL.");
		}
	}

	private void CopyFile(string sourceFilePath, string destFilePath)
	{
		if (!File.Exists(sourceFilePath))
		{
			string text = "Source file does not exist when trying to copy: " + sourceFilePath;
			ULS.SendTraceTag(6112161u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, text);
			throw new SPException(text);
		}
		if (!SPAdministrationServiceUtilities.IsCurrentUserMachineAdmin())
		{
			SPAdministrationOperation administrationOperation = SPAdministrationOperationClient.AdministrationOperation;
			if (!administrationOperation.DoFileCopy(sourceFilePath, destFilePath, overwrite: true))
			{
				throw new SPException(string.Format(CultureInfo.InvariantCulture, "Error occured while copying the file in the admin service: {0} to {1}", new object[2] { sourceFilePath, destFilePath }));
			}
		}
		else
		{
			if (File.Exists(destFilePath))
			{
				string text2 = destFilePath + Guid.NewGuid();
				ULS.SendTraceTag(6112162u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Backup the destination file that already exists: " + text2);
				File.Copy(destFilePath, text2, overwrite: true);
			}
			File.Copy(sourceFilePath, destFilePath, overwrite: true);
		}
	}
}
