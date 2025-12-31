using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Set", "SPProfileServiceApplicationProxy", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.Medium)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletSetProfileServiceApplicationProxy : SPCmdlet
{
	private SPServiceApplicationProxyPipeBind m_ServiceApplicationProxy;

	private string m_Name;

	private bool m_fDefaultProxyGroup;

	private SPSitePipeBind m_SiteMySiteHost;

	private SPPrefixPipeBind m_MySiteManagedPath;

	private string m_SiteNamingConflictResolution;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	[ValidateNotNull]
	public SPServiceApplicationProxyPipeBind Identity
	{
		get
		{
			return m_ServiceApplicationProxy;
		}
		set
		{
			m_ServiceApplicationProxy = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = false)]
	public string Name
	{
		get
		{
			return m_Name;
		}
		set
		{
			m_Name = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = false)]
	public SwitchParameter DefaultProxyGroup
	{
		get
		{
			return m_fDefaultProxyGroup;
		}
		set
		{
			m_fDefaultProxyGroup = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = true)]
	public SPSitePipeBind MySiteHostLocation
	{
		get
		{
			return m_SiteMySiteHost;
		}
		set
		{
			m_SiteMySiteHost = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = true)]
	public SPPrefixPipeBind MySiteManagedPath
	{
		get
		{
			return m_MySiteManagedPath;
		}
		set
		{
			m_MySiteManagedPath = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = false)]
	[ValidateSet(new string[] { "None", "Resolve", "Block" }, IgnoreCase = true)]
	public string SiteNamingConflictResolution
	{
		get
		{
			return m_SiteNamingConflictResolution;
		}
		set
		{
			m_SiteNamingConflictResolution = value;
		}
	}

	protected override void InternalValidate()
	{
		SPServiceApplicationProxy sPServiceApplicationProxy = Identity.Read();
		if (null == sPServiceApplicationProxy || !(sPServiceApplicationProxy is Microsoft.Office.Server.Administration.UserProfileApplicationProxy))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidIdentity")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		string name = Name;
		if (name != null)
		{
			Microsoft.Office.Server.Administration.UserProfileServiceProxy userProfileServiceProxy = sPServiceApplicationProxy.Parent as Microsoft.Office.Server.Administration.UserProfileServiceProxy;
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = userProfileServiceProxy.ApplicationProxies[name];
			if (userProfileApplicationProxy != null && userProfileApplicationProxy.Id != sPServiceApplicationProxy.Id)
			{
				WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_AppProxyNameConflict")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
		}
		if (SPServiceApplicationProxyUtilities.GetPartitionOptions(sPServiceApplicationProxy) != SPPartitionOptions.UnPartitioned && MySiteHostLocation != null)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_NoMySiteHostLocationForPartitionMode")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		Exception ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateMySiteHostLocation(MySiteHostLocation, sPServiceApplicationProxy, null);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateMySiteManagedPath(MySiteManagedPath, MySiteHostLocation);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateSiteNamingConflictResolution(SiteNamingConflictResolution, MySiteHostLocation);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = Identity.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		string name = Name;
		SPSite sPSite = ((MySiteHostLocation != null) ? MySiteHostLocation.Read() : null);
		SPPrefix mySiteManagedPath = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetMySiteManagedPath(MySiteManagedPath, sPSite);
		SiteNameFormat siteNamingConflictResolution = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetSiteNamingConflictResolution(SiteNamingConflictResolution);
		if (!ShouldProcess(userProfileApplicationProxy.ToString()))
		{
			return;
		}
		if (!string.IsNullOrEmpty(name))
		{
			userProfileApplicationProxy.Name = name;
		}
		if (sPSite != null)
		{
			using (SPSiteAdministration sPSiteAdministration = new SPSiteAdministration(sPSite.ID))
			{
				if (!sPSiteAdministration.RootWebProvisioned)
				{
					sPSiteAdministration.ApplyWebTemplate("SPSMSITEHOST#0");
				}
			}
			userProfileApplicationProxy.SetMySiteHost(SPServiceApplicationUtilities.DefaultPartitionId, sPSite, mySiteManagedPath, siteNamingConflictResolution);
		}
		userProfileApplicationProxy.Update();
		if (DefaultProxyGroup.IsPresent)
		{
			SPServiceApplicationProxyGroup sPServiceApplicationProxyGroup = SPServiceApplicationProxyGroup.Default;
			if ((bool)DefaultProxyGroup)
			{
				sPServiceApplicationProxyGroup.Add(userProfileApplicationProxy);
			}
			else
			{
				sPServiceApplicationProxyGroup.Remove(userProfileApplicationProxy.Id);
			}
			sPServiceApplicationProxyGroup.Update();
		}
	}
}
