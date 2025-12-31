using System.Management.Automation;
using System.Security.Permissions;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Mount", "SPStateServiceDatabase")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
internal sealed class MountStateServiceDatabaseCmdlet : CreateStateServiceDatabaseCmdlet
{
	protected override StateDatabase CreateDataObject()
	{
		StateDatabase stateDatabase = base.CreateDataObject();
		stateDatabase.Update();
		return stateDatabase;
	}
}
