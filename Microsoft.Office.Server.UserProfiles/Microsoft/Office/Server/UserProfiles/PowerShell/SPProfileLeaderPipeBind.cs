using System.Security.Permissions;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPProfileLeaderPipeBind : SPCmdletPipeBind<Leader>
{
	private string m_accountName;

	private Leader m_pipedObject;

	public SPProfileLeaderPipeBind(string accountName)
	{
		m_accountName = accountName;
	}

	public SPProfileLeaderPipeBind(Leader inputObject)
		: base(inputObject)
	{
	}

	protected override void Discover(Leader Leader)
	{
		m_accountName = Leader.AccountName;
		m_pipedObject = Leader;
	}

	public override Leader Read()
	{
		if (m_pipedObject != null)
		{
			return m_pipedObject;
		}
		return new Leader(m_accountName);
	}
}
