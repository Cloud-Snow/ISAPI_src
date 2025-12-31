using System;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[ActionBaseType(typeof(SPSearchDatabaseAction))]
[BackwardsCompatibleSchemaVersion("4.0.196.0")]
[Guid("E54BBEDA-DB65-4F86-AAD7-E37C28026C2B")]
[TargetSchemaVersion("4.0.196.0")]
[TargetUpgradableObject(typeof(SPSearchDatabase))]
internal sealed class SPSearchDatabaseSequence : SPDatabaseSequence, IBuildVersioned
{
	internal static int ExecuteSqlFileTimeOut => 0;

	internal SPSearchDatabase SearchDatabase => base.UpgradableObject as SPSearchDatabase;

	protected override string DatabaseConnectionString
	{
		get
		{
			if (!(SearchDatabase == null))
			{
				return SearchDatabase.DatabaseConnectionString;
			}
			return null;
		}
	}

	internal SPDatabaseManager DatabaseManager => new SPDatabaseManager(base.SqlSession);

	internal SPSearchServiceInstance SearchServiceInstance
	{
		get
		{
			SPServer sPServer = base.HierarchyManager.ParentObject(SearchDatabase) as SPServer;
			if (sPServer != null)
			{
				return sPServer.ServiceInstances.GetValue<SPSearchServiceInstance>();
			}
			return null;
		}
	}

	Version IBuildVersioned.TargetBuildVersion => SearchAdminUtils.CurrentBuildVersion;

	Version IBuildVersioned.BuildVersion
	{
		get
		{
			return GetVersion(SPConstant.BuildVersionId, SPConstant.WSSv3SP2BuildVersion);
		}
		set
		{
			SetVersion(SPConstant.BuildVersionId, value);
		}
	}

	Version IBuildVersioned.MinSupportedBuildVersion => SPConstant.WSSv3SP2BuildVersion;

	public override bool NeedsUpgrade
	{
		get
		{
			return base.NeedsUpgrade;
		}
		set
		{
			base.NeedsUpgrade = value;
			SearchAdminUtils.SetStringProperty(base.SqlSession, "SearchDatabaseVersionId", base.Id.ToString());
		}
	}

	public override void Upgrade()
	{
		TriState isBackwardsCompatible = IsBackwardsCompatible;
		if (isBackwardsCompatible == TriState.NA)
		{
			ULS.SendTraceTag(1702323760u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SPSearchDatabase.Upgrade: WSS Search database: '{0}' has a schema version that is not supported by this farm.", base.Database.Name);
			ULS.SendMappedEventTag(1702323761u, ULSEvent.eventULS5617, SPResource.GetString("UnsupportedUpgrade"));
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "The search database: '{0}' could not be upgraded because it has a schema version that is not supported in this farm.", new object[1] { base.Database.Name }));
		}
		base.Log.DebugTag(2474577u, string.Format(CultureInfo.InvariantCulture, "Begin SPSearchDatabaseSequence.Upgrade for database '{0}'.", new object[1] { SearchDatabase.Name }));
		base.Upgrade();
		SPStoredProcedureVerifier sPStoredProcedureVerifier = SearchAdminUtils.InstantiateSPStoredProcedureVerifier(this, DatabaseManager, base.Log, ExecuteSqlFileTimeOut);
		base.Log.DebugTag(2474578u, "Refreshing stored procedures and functions.");
		sPStoredProcedureVerifier.RefreshAll();
	}

	public override void PostUpgrade()
	{
		base.Log.DebugTag(2474579u, string.Format(CultureInfo.InvariantCulture, "Begin SPSearchDatabaseSequence.PostUpgrade for database '{0}'.", new object[1] { SearchDatabase.Name }));
		base.Log.DebugTag(2474580u, string.Format(CultureInfo.InvariantCulture, "Verifying that no previously validated stored procedure, stored function , trigger and/or view has been dropped."));
		SearchAdminUtils.RetrieveIncorrectlyModifiedStoredProcedures(this, DatabaseManager, base.Log, ExecuteSqlFileTimeOut);
		base.PostUpgrade();
		base.Log.DebugTag(2474581u, string.Format(CultureInfo.InvariantCulture, "Configure the database version property '{0}' to '{1}'.", new object[2]
		{
			"00000000-0000-0000-0000-000000000000",
			((IBuildVersioned)this).TargetBuildVersion.ToString()
		}));
		SearchAdminUtils.SetStringProperty(base.SqlSession, "00000000-0000-0000-0000-000000000000", SearchAdminUtils.CurrentBuildVersion.ToString());
		SPSearchJobDefinition.ProvisionJob();
	}
}
