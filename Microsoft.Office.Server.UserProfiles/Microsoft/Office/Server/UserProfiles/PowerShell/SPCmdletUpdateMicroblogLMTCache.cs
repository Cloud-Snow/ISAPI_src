using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Update", "SPRepopulateMicroblogLMTCache", SupportsShouldProcess = false, ConfirmImpact = ConfirmImpact.Low)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletUpdateMicroblogLMTCache : SPCmdlet
{
	private SPServiceApplicationProxyPipeBind m_Proxy;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_userProfileApplicationProxy;

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	[ValidateNotNull]
	public SPServiceApplicationProxyPipeBind ProfileServiceApplicationProxy
	{
		get
		{
			return m_Proxy;
		}
		set
		{
			m_Proxy = value;
		}
	}

	protected override void InternalValidate()
	{
		m_userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (null == m_userProfileApplicationProxy)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplicationProxy")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		if (Microsoft.Office.Server.FeedCache.FeedCacheManager.RepopulateLMT(m_userProfileApplicationProxy))
		{
			WriteObject(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_RepopulationStarted")));
		}
		else
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_RepopulationFailed")), ErrorCategory.NotSpecified, this);
		}
	}
}
