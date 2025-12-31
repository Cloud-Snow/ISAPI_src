using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Move", "SPProfileManagedMetadataProperty", SupportsShouldProcess = true)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletMigrateDataForOneTaxonomicProfileProperty : SPCmdlet
{
	private SPServiceApplicationProxyPipeBind m_profileServiceApplicationProxy;

	private string m_termSetName;

	private string m_propertyName;

	private bool m_availableForTagging;

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	[ValidateNotNull]
	public SPServiceApplicationProxyPipeBind ProfileServiceApplicationProxy
	{
		get
		{
			return m_profileServiceApplicationProxy;
		}
		set
		{
			m_profileServiceApplicationProxy = value;
		}
	}

	[Parameter(Mandatory = true)]
	[ValidateNotNull]
	public string Identity
	{
		get
		{
			return m_propertyName;
		}
		set
		{
			m_propertyName = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string TermSetName
	{
		get
		{
			return m_termSetName;
		}
		set
		{
			m_termSetName = value;
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter AvailableForTagging
	{
		get
		{
			return m_availableForTagging;
		}
		set
		{
			m_availableForTagging = value;
		}
	}

	protected override string ConfirmationMessage => m_propertyName;

	protected override void InternalValidate()
	{
		throw new NotImplementedException();
	}

	protected override void InternalProcessRecord()
	{
		throw new NotSupportedException();
	}
}
