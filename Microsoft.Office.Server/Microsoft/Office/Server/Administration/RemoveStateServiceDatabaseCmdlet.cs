using System.Management.Automation;
using System.Security.Permissions;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Remove", "SPStateServiceDatabase", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
internal sealed class RemoveStateServiceDatabaseCmdlet : DeleteStateServiceDatabaseCmdlet
{
	protected override void DeleteDataObject()
	{
		DeleteDataObject(dropDb: true);
	}
}
