using System;
using System.Collections.Specialized;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.SocialData;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Add", "PluggableSecurityTrimmer", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.Medium)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletAddPluggableSecurityTrimmer : SPCmdlet
{
	private Guid m_UserProfileApplicationProxyId;

	private int m_PlugInId;

	private string m_QualifiedTypeName = "Microsoft.Office.Server.SocialData.SocialSecurityTrimmer,Microsoft.Office.Server.UserProfiles,Version=14.0.0.0,Culture=neutral,PublicKeyToken=71e9bce111e9429c";

	private NameValueCollection m_CustomProperties;

	[Parameter(Mandatory = true, ValueFromPipeline = false, Position = 0)]
	[ValidateNotNull]
	public Guid UserProfileApplicationProxyId
	{
		get
		{
			return m_UserProfileApplicationProxyId;
		}
		set
		{
			m_UserProfileApplicationProxyId = value;
		}
	}

	[Parameter(Mandatory = true, ValueFromPipeline = false)]
	public int PlugInId
	{
		get
		{
			return m_PlugInId;
		}
		set
		{
			m_PlugInId = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = false)]
	public string QualifiedTypeName
	{
		get
		{
			return m_QualifiedTypeName;
		}
		set
		{
			m_QualifiedTypeName = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = false)]
	public NameValueCollection CustomProperties
	{
		get
		{
			return m_CustomProperties;
		}
		set
		{
			m_CustomProperties = value;
		}
	}

	protected override void InternalValidate()
	{
		SPServiceApplicationProxy sPServiceApplicationProxy = SPFarm.Local.GetObject(UserProfileApplicationProxyId) as SPServiceApplicationProxy;
		if (null == sPServiceApplicationProxy || !(sPServiceApplicationProxy is Microsoft.Office.Server.Administration.UserProfileApplicationProxy))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplicationProxyId")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (PlugInId < 0)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidPlugInId")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = SPFarm.Local.GetObject(UserProfileApplicationProxyId) as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (ShouldProcess(userProfileApplicationProxy.ToString()))
		{
			PluggableSocialSecurityTrimmerManager.RegisterPluggableSecurityTrimmer(UserProfileApplicationProxyId, PlugInId, QualifiedTypeName, (CustomProperties != null) ? CustomProperties : new NameValueCollection());
		}
	}
}
