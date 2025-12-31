using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("New", "SPProfileServiceApplicationProxy", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.Low, DefaultParameterSetName = "Uri")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletNewProfileServiceApplicationProxy : SPCmdlet
{
	private string m_Name;

	private SPServiceApplicationPipeBind m_ProfileServiceApplication;

	private Uri m_Uri;

	private bool m_fDefaultProxyGroup;

	private bool m_fPartitioned;

	[Parameter(Mandatory = false)]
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

	[Parameter(Mandatory = true, ParameterSetName = "Application")]
	[ValidateNotNull]
	public SPServiceApplicationPipeBind ServiceApplication
	{
		get
		{
			return m_ProfileServiceApplication;
		}
		set
		{
			m_ProfileServiceApplication = value;
		}
	}

	[Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Uri")]
	[ValidateNotNull]
	public Uri Uri
	{
		get
		{
			return m_Uri;
		}
		set
		{
			m_Uri = value;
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

	[Parameter(Mandatory = false, ValueFromPipeline = false)]
	public SwitchParameter PartitionMode
	{
		get
		{
			return m_fPartitioned;
		}
		set
		{
			m_fPartitioned = value;
		}
	}

	private static Microsoft.Office.Server.Administration.UserProfileServiceProxy UserProfileServiceProxy => SPFarm.Local.ServiceProxies.GetValue<Microsoft.Office.Server.Administration.UserProfileServiceProxy>();

	protected override void InternalValidate()
	{
		if (null == UserProfileServiceProxy)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileServiceProxy")), ErrorCategory.InvalidOperation, this);
			SkipProcessCurrentRecord();
		}
		if (Name != null)
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = UserProfileServiceProxy.ApplicationProxies[Name];
			if (userProfileApplicationProxy != null)
			{
				WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_AppProxyNameConflict")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
		}
		switch (base.ParameterSetName)
		{
		case "Uri":
			if (!Uri.IsWellFormedUriString(Uri.OriginalString, UriKind.Absolute))
			{
				WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUri")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
			break;
		case "Application":
		{
			SPServiceApplication sPServiceApplication = ServiceApplication.Read();
			if (null == sPServiceApplication || !(sPServiceApplication is Microsoft.Office.Server.Administration.UserProfileApplication))
			{
				WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplication")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
			break;
		}
		}
	}

	protected override void InternalProcessRecord()
	{
		string text = Name;
		if (text == null)
		{
			text = "ProfileServiceApplicationProxy_" + Guid.NewGuid().ToString();
		}
		Uri serviceApplicationAddress = null;
		switch (base.ParameterSetName)
		{
		case "Uri":
			serviceApplicationAddress = Uri;
			break;
		case "Application":
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = ServiceApplication.Read() as Microsoft.Office.Server.Administration.UserProfileApplication;
			serviceApplicationAddress = userProfileApplication.Uri;
			break;
		}
		}
		SPPartitionOptions partitionOptions = (PartitionMode ? SPPartitionOptions.UniquePartitionPerSubscription : SPPartitionOptions.UnPartitioned);
		if (!ShouldProcess(text))
		{
			return;
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = new Microsoft.Office.Server.Administration.UserProfileApplicationProxy(text, UserProfileServiceProxy, serviceApplicationAddress, partitionOptions);
		userProfileApplicationProxy.Update();
		try
		{
			userProfileApplicationProxy.Provision();
			if ((bool)DefaultProxyGroup)
			{
				SPServiceApplicationProxyGroup sPServiceApplicationProxyGroup = SPServiceApplicationProxyGroup.Default;
				sPServiceApplicationProxyGroup.Add(userProfileApplicationProxy);
				sPServiceApplicationProxyGroup.Update();
			}
		}
		catch
		{
			try
			{
				userProfileApplicationProxy.Unprovision(deleteData: false);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1731212137u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error unprovisioning UserProfileApplicationProxy: {0}", ex.ToString());
			}
			userProfileApplicationProxy.Delete();
			throw;
		}
		WriteObject(userProfileApplicationProxy);
	}
}
