using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.SocialData;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Get", "PluggableSecurityTrimmer")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletGetPluggableSecurityTrimmer : SPGetCmdletBase<Microsoft.Office.Server.UserProfiles.PowerShell.PluggableSecurityTrimmerOutput>
{
	private Guid m_UserProfileApplicationProxyId;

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

	protected override void InternalValidate()
	{
		SPServiceApplicationProxy sPServiceApplicationProxy = SPFarm.Local.GetObject(UserProfileApplicationProxyId) as SPServiceApplicationProxy;
		if (null == sPServiceApplicationProxy || !(sPServiceApplicationProxy is Microsoft.Office.Server.Administration.UserProfileApplicationProxy))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplicationProxyId")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override IEnumerable<Microsoft.Office.Server.UserProfiles.PowerShell.PluggableSecurityTrimmerOutput> RetrieveDataObjects()
	{
		foreach (KeyValuePair<int, KeyValuePair<string, NameValueCollection>> kvp in PluggableSocialSecurityTrimmerManager.GetRegisteredInfo(UserProfileApplicationProxyId))
		{
			KeyValuePair<int, KeyValuePair<string, NameValueCollection>> keyValuePair = kvp;
			int key = keyValuePair.Key;
			KeyValuePair<int, KeyValuePair<string, NameValueCollection>> keyValuePair2 = kvp;
			string key2 = keyValuePair2.Value.Key;
			KeyValuePair<int, KeyValuePair<string, NameValueCollection>> keyValuePair3 = kvp;
			yield return new Microsoft.Office.Server.UserProfiles.PowerShell.PluggableSecurityTrimmerOutput(key, key2, keyValuePair3.Value.Value);
		}
	}
}
