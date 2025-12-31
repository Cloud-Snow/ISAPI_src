using System.Management.Automation;
using System.Security.Permissions;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Dismount", "SPStateServiceDatabase", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
internal sealed class DismountStateServiceDatabaseCmdlet : DeleteStateServiceDatabaseCmdlet
{
	protected override void DeleteDataObject()
	{
		DeleteDataObject(dropDb: false);
	}
}
