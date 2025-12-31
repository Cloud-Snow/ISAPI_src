using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;

namespace Microsoft.Office.Server.Search.Administration;

internal abstract class BRSearchComponent : SPPersistedObject, IBackupRestore
{
	[Persisted]
	protected string serverName;

	[Persisted]
	protected string indexLocation;

	public string ServerName => serverName;

	public string IndexLocation => indexLocation;

	bool IBackupRestore.CanSelectForBackup
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	ulong IBackupRestore.DiskSizeRequired => 0uL;

	bool IBackupRestore.CanSelectForRestore
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	bool IBackupRestore.CanRenameOnRestore => true;

	public BRSearchComponent()
	{
	}

	public BRSearchComponent(string name, SPPersistedObject parent, string serverName, string indexLocation)
		: base(name, parent)
	{
		this.serverName = serverName;
		this.indexLocation = indexLocation;
	}

	public abstract void AddBackupObjects(SPBackupRestoreObject parent);

	bool IBackupRestore.OnAbort(object sender, SPBackupRestoreInformation args)
	{
		return true;
	}

	bool IBackupRestore.OnPrepareBackup(object sender, SPBackupInformation args)
	{
		args.SetParameter("SPServer", serverName);
		args.SetParameter("SPLocation", indexLocation);
		return true;
	}

	public virtual bool OnBackup(object sender, SPBackupInformation args)
	{
		if (SearchServiceApplication.HasFailures(args.Parent.Parent.Information))
		{
			if (!args.IsFailure)
			{
				args.FailureMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_OperationAborted);
			}
			return false;
		}
		return true;
	}

	public virtual bool OnBackupComplete(object sender, SPBackupInformation args)
	{
		if (SearchServiceApplication.HasFailures(args.Parent.Parent.Information))
		{
			if (!args.IsFailure)
			{
				args.FailureMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_OperationAborted);
			}
			return false;
		}
		return true;
	}

	bool IBackupRestore.OnPreRestore(object sender, SPRestoreInformation args)
	{
		return true;
	}

	public virtual bool OnRestore(object sender, SPRestoreInformation args)
	{
		if (args.RestoreMethod == SPRestoreMethodType.New)
		{
			serverName = args.GetParameter("SPNewServer");
			indexLocation = args.GetParameter("SPNewLocation");
		}
		else
		{
			serverName = args.GetParameter("SPServer");
			indexLocation = args.GetParameter("SPLocation");
		}
		return true;
	}

	bool IBackupRestore.OnPostRestore(object sender, SPRestoreInformation args)
	{
		return true;
	}
}
