using System.Management.Automation;
using System.Security.Permissions;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("New", "SPStateServiceDatabase")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
internal sealed class NewStateServiceDatabaseCmdlet : CreateStateServiceDatabaseCmdlet
{
	protected override StateDatabase CreateDataObject()
	{
		StateDatabase stateDatabase = base.CreateDataObject();
		stateDatabase.Provision();
		return stateDatabase;
	}
}
