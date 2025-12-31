using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Provides information about a backup operation, such as the location of the backup device.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPBackupInformation : SPBackupRestoreInformation
{
	public bool IsDifferentialBackupRequested
	{
		get
		{
			return GetParameterAsBool("SPRequestDifferentialBackup", defaultValue: false);
		}
		set
		{
			SetParameter("SPRequestDifferentialBackup", value.ToString());
		}
	}

	internal SPBackupInformation(SPBackupRestore br, SPBackupRestoreObject self)
		: base(br, self)
	{
	}
}
