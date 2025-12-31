using System;
using System.Globalization;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

internal abstract class SearchDatabaseSequence : SPDatabaseSequence, IBuildVersioned, Microsoft.Office.Server.Search.Upgrade.ICompatibleSearchDatabaseSchemaVersioned
{
	private SearchServiceApplication searchApplication;

	private Version adminComponentBackwardsCompatSchemaVer;

	private Version crawlComponentBackwardsCompatSchemaVer;

	private Version queryComponentBackwardsCompatSchemaVer;

	protected virtual Guid BuildVersionGuid => Guid.Empty;

	protected override string DatabaseConnectionString => SearchDatabase.DatabaseConnectionString;

	internal static int ExecuteSqlFileTimeOut => 0;

	internal abstract Microsoft.Office.Server.Search.Administration.DatabaseManager DatabaseManager { get; }

	internal abstract string SearchDatabaseVersionIdString { get; }

	internal SearchDatabase SearchDatabase => (SearchDatabase)base.UpgradableObject;

	internal SqlSession SqlSession => SearchDatabase.SqlSession;

	internal static string ServerName
	{
		get
		{
			SPServer local = SPServer.Local;
			if (local == null)
			{
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoFarm));
			}
			return local.Name;
		}
	}

	public SearchServiceApplication SearchApplication
	{
		get
		{
			if (searchApplication == null)
			{
				searchApplication = GetSearchApp();
			}
			return searchApplication;
		}
	}

	public override bool NeedsUpgrade
	{
		get
		{
			return base.NeedsUpgrade;
		}
		set
		{
			base.NeedsUpgrade = value;
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetStringProperty(SqlSession, SearchDatabaseVersionIdString, base.Id.ToString());
		}
	}

	Version IBuildVersioned.BuildVersion
	{
		get
		{
			Version version = GetVersion(BuildVersionGuid, Microsoft.Search.Upgrade.Constant.OSearch2010RTMVersion);
			base.Log.DebugTag(2474517u, string.Format(CultureInfo.InvariantCulture, "Search SearchDatabaseSequence returns BuildVersion '{0}'", new object[1] { (version == null) ? "(null)" : version.ToString() }));
			return version;
		}
		set
		{
			base.Log.DebugTag(2474518u, string.Format(CultureInfo.InvariantCulture, "Setting Search SearchDatabaseSequence version (guid '{0}') to BuildVersion '{1}'", new object[2]
			{
				BuildVersionGuid.ToString(),
				(value == null) ? "(null)" : value.ToString()
			}));
			SetVersion(BuildVersionGuid, value);
		}
	}

	Version IBuildVersioned.TargetBuildVersion
	{
		get
		{
			base.Log.DebugTag(2474519u, string.Format(CultureInfo.InvariantCulture, "Search SearchDatabaseSequence returns TargetBuildVersion '{0}'", new object[1] { Microsoft.Office.Server.Search.Administration.SearchAdminUtils.CurrentBuildVersion.ToString() }));
			return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.CurrentBuildVersion;
		}
	}

	Version IBuildVersioned.MinSupportedBuildVersion => Microsoft.Search.Upgrade.Constant.OSearch2010RTMVersion;

	Version Microsoft.Office.Server.Search.Upgrade.ICompatibleSearchDatabaseSchemaVersioned.BackwardsCompatibleSchemaVersionForAdminComponent
	{
		get
		{
			if (adminComponentBackwardsCompatSchemaVer == null)
			{
				adminComponentBackwardsCompatSchemaVer = (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetAttribute(GetType(), typeof(Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleAdminComponentSchemaVersionAttribute)) as Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleAdminComponentSchemaVersionAttribute).BackwardsCompatibleSchemaVersion;
				if (adminComponentBackwardsCompatSchemaVer == null)
				{
					adminComponentBackwardsCompatSchemaVer = ((ISchemaVersioned)this).TargetSchemaVersion;
				}
			}
			base.Log.DebugTag(2474520u, string.Format(CultureInfo.InvariantCulture, "Search SearchDatabaseSequence returns BackwardsCompatibleSchemaVersionForAdminComponent '{0}'", new object[1] { (adminComponentBackwardsCompatSchemaVer != null) ? adminComponentBackwardsCompatSchemaVer.ToString() : " null " }));
			return adminComponentBackwardsCompatSchemaVer;
		}
	}

	Version Microsoft.Office.Server.Search.Upgrade.ICompatibleSearchDatabaseSchemaVersioned.BackwardsCompatibleSchemaVersionForCrawlComponent
	{
		get
		{
			if (crawlComponentBackwardsCompatSchemaVer == null)
			{
				crawlComponentBackwardsCompatSchemaVer = (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetAttribute(GetType(), typeof(Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleCrawlComponentSchemaVersionAttribute)) as Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleCrawlComponentSchemaVersionAttribute).BackwardsCompatibleSchemaVersion;
				if (crawlComponentBackwardsCompatSchemaVer == null)
				{
					crawlComponentBackwardsCompatSchemaVer = ((ISchemaVersioned)this).TargetSchemaVersion;
				}
			}
			base.Log.DebugTag(2474521u, string.Format(CultureInfo.InvariantCulture, "Search SearchDatabaseSequence returns BackwardsCompatibleSchemaVersionForCrawlComponent '{0}'", new object[1] { (crawlComponentBackwardsCompatSchemaVer != null) ? crawlComponentBackwardsCompatSchemaVer.ToString() : " null " }));
			return crawlComponentBackwardsCompatSchemaVer;
		}
	}

	Version Microsoft.Office.Server.Search.Upgrade.ICompatibleSearchDatabaseSchemaVersioned.BackwardsCompatibleSchemaVersionForQueryComponent
	{
		get
		{
			if (queryComponentBackwardsCompatSchemaVer == null)
			{
				queryComponentBackwardsCompatSchemaVer = (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetAttribute(GetType(), typeof(Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleQueryComponentSchemaVersionAttribute)) as Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleQueryComponentSchemaVersionAttribute).BackwardsCompatibleSchemaVersion;
				if (queryComponentBackwardsCompatSchemaVer == null)
				{
					queryComponentBackwardsCompatSchemaVer = ((ISchemaVersioned)this).TargetSchemaVersion;
				}
			}
			base.Log.DebugTag(2474522u, string.Format(CultureInfo.InvariantCulture, "Search SearchDatabaseSequence returns BackwardsCompatibleSchemaVersionForQueryComponent '{0}'", new object[1] { (queryComponentBackwardsCompatSchemaVer != null) ? queryComponentBackwardsCompatSchemaVer.ToString() : " null " }));
			return queryComponentBackwardsCompatSchemaVer;
		}
	}

	public override TriState IsBackwardsCompatible
	{
		get
		{
			SearchServiceInstance instance = SearchServiceInstance.GetInstance(ServerName);
			object obj = ((instance != null) ? instance.BackwardsCompatibilityCheckForComponent : null);
			if (obj == null)
			{
				base.Log.DebugTag(2474526u, "SearchDatabaseSequence::IsBackwardsCompatible check was not invoked by a search component");
				TriState triState = IsApplicationBackwardsCompatible(obj);
				if (triState == TriState.True)
				{
					return base.IsBackwardsCompatible;
				}
				return triState;
			}
			return IsApplicationBackwardsCompatible(obj);
		}
	}

	private TriState IsApplicationBackwardsCompatible(object component)
	{
		Version version = ((ISchemaVersioned)this).SchemaVersion;
		if (version == null)
		{
			version = SPDatabaseSequence.MinSupportedSchemaVersion;
		}
		if (version > ((ISchemaVersioned)this).TargetSchemaVersion)
		{
			return TriState.NA;
		}
		if (component == null)
		{
			Version backwardsCompatibleSchemaVersionForAdminComponent = ((Microsoft.Office.Server.Search.Upgrade.ICompatibleSearchDatabaseSchemaVersioned)this).BackwardsCompatibleSchemaVersionForAdminComponent;
			Version backwardsCompatibleSchemaVersionForCrawlComponent = ((Microsoft.Office.Server.Search.Upgrade.ICompatibleSearchDatabaseSchemaVersioned)this).BackwardsCompatibleSchemaVersionForCrawlComponent;
			Version backwardsCompatibleSchemaVersionForQueryComponent = ((Microsoft.Office.Server.Search.Upgrade.ICompatibleSearchDatabaseSchemaVersioned)this).BackwardsCompatibleSchemaVersionForQueryComponent;
			if (version >= backwardsCompatibleSchemaVersionForAdminComponent && version >= backwardsCompatibleSchemaVersionForCrawlComponent && version >= backwardsCompatibleSchemaVersionForQueryComponent)
			{
				return TriState.True;
			}
			return TriState.False;
		}
		SearchComponent searchComponent = (SearchComponent)component;
		ComponentRole componentRole = searchComponent.ComponentRole;
		base.Log.DebugTag(2474523u, string.Format(CultureInfo.InvariantCulture, "SearchDatabaseSequence::IsApplicationBackwardsCompatible was invoked by the '{0}' component", new object[1] { searchComponent.Name }));
		Version version2;
		switch (componentRole)
		{
		case ComponentRole.Admin:
			version2 = ((Microsoft.Office.Server.Search.Upgrade.ICompatibleSearchDatabaseSchemaVersioned)this).BackwardsCompatibleSchemaVersionForAdminComponent;
			break;
		case ComponentRole.Crawl:
			version2 = ((Microsoft.Office.Server.Search.Upgrade.ICompatibleSearchDatabaseSchemaVersioned)this).BackwardsCompatibleSchemaVersionForCrawlComponent;
			break;
		default:
			return TriState.False;
		}
		if (version >= version2)
		{
			base.Log.DebugTag(2474524u, string.Format(CultureInfo.InvariantCulture, "Schema version compatibility check passed! The database: '{0}' has a schema version: '{1}' that is compatible with the backward compatibility schema versions: '{2}' of the component: '{3}'.", base.Database.Name, version.ToString(), version2.ToString(), searchComponent.Name));
			return TriState.True;
		}
		base.Log.WarningTag(2474525u, string.Format(CultureInfo.InvariantCulture, "Schema version compatibility check failed! The database: '{0}'on server: '{1}' has a schema version: '{2}' that is less than the backward compatibility schema versions: '{3}' of the component: '{4}'.", base.Database.Name, base.Database.Server.DisplayName, version.ToString(), version2.ToString(), searchComponent.Name));
		return TriState.False;
	}

	public override void Upgrade()
	{
		TriState isBackwardsCompatible = IsBackwardsCompatible;
		if (isBackwardsCompatible == TriState.NA)
		{
			base.Log.ErrorTag(2474527u, string.Format(CultureInfo.InvariantCulture, "Schema version compatibility check failed! The database: '{0}' on the server: '{1}' has a schema version: '{2}' that is greater than the target schema version: '{3}'supported by the farm.", base.Database.Name, base.Database.Server.DisplayName, ((ISchemaVersioned)this).SchemaVersion.ToString(), ((ISchemaVersioned)this).TargetSchemaVersion.ToString()));
			ULS.SendMappedEventTag(1702323513u, ULSEvent.eventLowDownTimeOSSUpgradeFailed, base.Database.Name, base.Database.Server.DisplayName, SearchApplication.Name, ((ISchemaVersioned)this).SchemaVersion.ToString(), ((ISchemaVersioned)this).TargetSchemaVersion.ToString());
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.UnSupportedSearchDatabase), new object[1] { base.Database.Name }));
		}
		base.Log.DebugTag(2474528u, string.Format(CultureInfo.InvariantCulture, "Executing upgrade script on search Database '{0}'", new object[1] { SearchDatabase.FullName }));
		base.Upgrade();
		SPStoredProcedureVerifier sPStoredProcedureVerifier = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.InstantiateSPStoredProcedureVerifier(this, DatabaseManager, base.Log, ExecuteSqlFileTimeOut);
		base.Log.DebugTag(2474529u, "Refreshing stored procedures and functions.");
		sPStoredProcedureVerifier.RefreshAll();
	}

	public override void PostUpgrade()
	{
		base.Log.DebugTag(2474530u, string.Format(CultureInfo.InvariantCulture, "Executing post-upgrade script on database '{0}'", new object[1] { SearchDatabase.FullName }));
		base.Log.DebugTag(2474531u, string.Format(CultureInfo.InvariantCulture, "Configure the database version property '{0}' to '{1}'.", new object[2]
		{
			BuildVersionGuid.ToString(),
			((IBuildVersioned)this).TargetBuildVersion.ToString()
		}));
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetStringProperty(SqlSession, BuildVersionGuid.ToString(), ((IBuildVersioned)this).TargetBuildVersion.ToString());
		base.Log.DebugTag(2474560u, "Verifying that no previously validated stored procedure, stored function , trigger and/or view has been dropped.");
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.RetrieveIncorrectlyModifiedStoredProcedures(this, DatabaseManager, base.Log, ExecuteSqlFileTimeOut);
		base.PostUpgrade();
	}

	protected abstract SearchServiceApplication GetSearchApp();
}
