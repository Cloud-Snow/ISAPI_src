using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.SharepointIsolation;
using Microsoft.Office.Server.Search.Upgrade;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("05F62BE6-0050-4C9D-89A7-AE1A25AFA175")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SearchAdminDatabase : SearchDatabase
{
	[Persisted]
	private bool hasBackupComponent;

	protected override string FriendlyName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminDatabase_BR_TypeFmt_Text);

	protected override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminDatabase_BR_Description_Text);

	internal override Microsoft.Office.Server.Search.Administration.DatabaseManager DatabaseManager => new Microsoft.Office.Server.Search.Administration.ApplicationAdminDatabaseManager(base.SqlSession);

	protected override Guid VersionGuid => typeof(Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseSequence).GUID;

	protected override string InvalidDatabaseLocalizedExceptionMessage => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidSearchAdminDatabase);

	public SearchAdminDatabase()
	{
	}

	public SearchAdminDatabase(string name, SPDatabaseServiceInstance databaseService)
		: base(name, databaseService)
	{
	}

	public static SearchAdminDatabase CreateInstance(SPFarm farm, SPDatabaseParameters databaseParameters)
	{
		return CreateInstance(farm, databaseParameters, SPDatabaseValidation.None);
	}

	public static SearchAdminDatabase CreateInstance(SPFarm farm, SPDatabaseParameters databaseParameters, SPDatabaseValidation validationParameters)
	{
		return SearchDatabase.CreateInstance<SearchAdminDatabase>(new Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters(databaseParameters), validationParameters);
	}

	public static SearchAdminDatabase CreateNew(SPFarm farm, SPDatabaseParameters databaseParameters)
	{
		SearchAdminDatabase searchAdminDatabase = CreateInstance(farm, databaseParameters);
		searchAdminDatabase.Provision();
		return searchAdminDatabase;
	}

	public override void AddBackupObjects(SPBackupRestoreObject parent)
	{
		if (parent == null)
		{
			throw new ArgumentNullException("parent");
		}
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", FriendlyName);
		sPBackupRestoreObject.Information.SetParameter("SPDescription", Description);
		if (hasBackupComponent)
		{
			Microsoft.Office.Server.Search.Administration.BRAdminComponent child = GetChild<Microsoft.Office.Server.Search.Administration.BRAdminComponent>();
			((IBackupRestore)child).AddBackupObjects(sPBackupRestoreObject);
		}
	}

	public override bool OnBackup(object sender, SPBackupInformation args)
	{
		args.SetParameter("SearchServiceApplicationName", args.Parent.IBackupRestore.Name);
		return base.OnBackup(sender, args);
	}

	public override bool OnPreRestore(object sender, SPRestoreInformation args)
	{
		SPBackupRestoreParameter parameterObject = args.GetParameterObject("SearchServiceApplicationName");
		if (parameterObject != null)
		{
			if (args.Initializing)
			{
				parameterObject.InputDescription = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_NewSearchServiceApplicationName);
			}
			else
			{
				args.Parent.Information.SetParameter("SPNewName", parameterObject.InputValue);
				if (args.Parent.CurrentPhase == SPBackupRestorePhaseType.NotSelected)
				{
					((SearchServiceApplication)args.Parent.IBackupRestore).OnPreRestore(args.Parent.Information as SPRestoreInformation);
				}
			}
		}
		return base.OnPreRestore(sender, args);
	}

	public override bool OnRestore(object sender, SPRestoreInformation args)
	{
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ValidateRestoreTypeForSPFSKU(args.RestoreMethod);
		if (args.Parent.CurrentPhase == SPBackupRestorePhaseType.NotSelected)
		{
			SearchServiceApplication.UpdateIgnoreSPUpdatedConcurrencyException("Restoring SearchServiceApplication - OnRestoreEvent", delegate
			{
				args.Parent.IBackupRestore.OnRestore(sender, args.Parent.Information as SPRestoreInformation);
			}, delegate
			{
				SPPersistedObject sPPersistedObject = args.Parent.IBackupRestore as SPPersistedObject;
				object obj = sPPersistedObject.Clone();
				(obj as IBackupRestore).OnRestore(sender, args.Parent.Information as SPRestoreInformation);
				sPPersistedObject.Uncache();
			}, 3);
			foreach (SPBackupRestoreObject child in args.Parent.Children)
			{
				if (child.IBackupRestore is SPIisWebServiceEndpoint)
				{
					child.IBackupRestore.OnRestore(sender, child.Information as SPRestoreInformation);
				}
			}
		}
		return base.OnRestore(sender, args);
	}

	public override bool OnPostRestore(object sender, SPRestoreInformation args)
	{
		if (args.Parent.CurrentPhase == SPBackupRestorePhaseType.NotSelected)
		{
			SearchServiceApplication.UpdateIgnoreSPUpdatedConcurrencyException("Restoring SearchServiceApplication - OnPostRestoreEvent", delegate
			{
				args.Parent.IBackupRestore.OnPostRestore(sender, args.Parent.Information as SPRestoreInformation);
			}, delegate
			{
				SPPersistedObject sPPersistedObject = args.Parent.IBackupRestore as SPPersistedObject;
				object obj = sPPersistedObject.Clone();
				(obj as IBackupRestore).OnPostRestore(sender, args.Parent.Information as SPRestoreInformation);
				sPPersistedObject.Uncache();
			}, 3);
			foreach (SPBackupRestoreObject child in args.Parent.Children)
			{
				if (child.IBackupRestore is SPIisWebServiceEndpoint)
				{
					child.IBackupRestore.OnPostRestore(sender, child.Information as SPRestoreInformation);
				}
			}
		}
		return base.OnPostRestore(sender, args);
	}

	public void EnsureTopologyInConfigDB(AdminComponent ac)
	{
		if (!hasBackupComponent)
		{
			hasBackupComponent = true;
			Update();
		}
		Microsoft.Office.Server.Search.Administration.BRAdminComponent bRAdminComponent = GetChild<Microsoft.Office.Server.Search.Administration.BRAdminComponent>();
		if (bRAdminComponent == null)
		{
			bRAdminComponent = new Microsoft.Office.Server.Search.Administration.BRAdminComponent(string.Empty, this, ac);
			bRAdminComponent.Provision();
			bRAdminComponent.Update();
		}
		bRAdminComponent.EnsureTopologyInConfigDB(ac);
	}

	public bool IsMajorVersion15OrAbove()
	{
		Version dBVersion = GetDBVersion();
		return dBVersion.Major >= 15;
	}

	public Version GetDBVersion()
	{
		Version versionForId = GetVersionForId(typeof(Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseSequence).GUID, null);
		if (versionForId == null)
		{
			ULS.SendTraceTag(1127436u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0}.{1} is not a valid search admin database", base.Server.Name, base.Name);
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidSearchAdminDatabase), new object[2]
			{
				base.Server.Name,
				base.Name
			}));
		}
		return versionForId;
	}
}
