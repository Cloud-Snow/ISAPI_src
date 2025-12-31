using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration.Backup;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("BB3D7F80-36C9-486e-A796-FF2068886209")]
internal class BRAdminComponent : Microsoft.Office.Server.Search.Administration.BRSearchComponent, IBackupRestore
{
	string IBackupRestore.Name
	{
		get
		{
			if (!string.IsNullOrEmpty(indexLocation) && !string.IsNullOrEmpty(serverName))
			{
				return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_AdminComponent_Name_Text), new object[2]
				{
					indexLocation.Substring(0, 2),
					serverName
				});
			}
			return "";
		}
		set
		{
		}
	}

	public BRAdminComponent()
	{
	}

	public BRAdminComponent(string name, SearchAdminDatabase parent, AdminComponent component)
		: base(name, parent, component.ServerName, component.IndexLocation)
	{
	}

	public void EnsureTopologyInConfigDB(AdminComponent component)
	{
		if (serverName != component.ServerName || indexLocation != component.IndexLocation)
		{
			serverName = component.ServerName;
			indexLocation = component.IndexLocation;
			Update();
		}
	}

	public override void AddBackupObjects(SPBackupRestoreObject parent)
	{
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_AdminComponent_Type_Text));
		sPBackupRestoreObject.Information.SetParameter("SPDescription", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_AdminComponent_Description_Text));
	}

	public override bool OnRestore(object sender, SPRestoreInformation args)
	{
		if (SearchServiceApplication.HasFailures(args.Parent.Parent.Information))
		{
			if (!args.IsFailure)
			{
				args.FailureMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_OperationAborted);
			}
			return false;
		}
		base.OnRestore(sender, args);
		return true;
	}
}
