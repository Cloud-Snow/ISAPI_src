using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

[Cmdlet("Uninstall", "FASTSearchAdminDatabase")]
internal sealed class UninstallAdminDatabaseCommand : AdminDatabaseCommandBase
{
	public const string UNINSTALL_DATABASE_COMMAND = "Uninstall-FASTSearchAdminDatabase";

	internal override void ProcessRecordInternal(Provisioning p)
	{
		p.UninstallDatabase();
	}
}
