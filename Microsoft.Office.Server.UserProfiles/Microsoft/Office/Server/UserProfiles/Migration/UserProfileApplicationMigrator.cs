using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Diagnostics;
using System.IO;
using System.Linq;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles.Migration;

internal sealed class UserProfileApplicationMigrator
{
	private const int maxBatchSize = 500;

	private SPClaimMigrationContext migrationContext;

	private SqlSession session;

	private int batchSize = 500;

	private List<Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity> migrationEntities;

	public int BatchSize
	{
		get
		{
			return batchSize;
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			if (value > 500)
			{
				batchSize = 500;
			}
			else
			{
				batchSize = value;
			}
		}
	}

	internal Microsoft.Office.Server.Administration.UserProfileApplication UserProfileApplication { get; private set; }

	internal string SqlConnectionString { get; private set; }

	internal string DbSchema { get; private set; }

	internal SPSiteSubscription SiteSubscription { get; private set; }

	internal IMigrateEntityCallback EntityMigrator { get; private set; }

	internal SPClaimMigrationContext MigrationContext
	{
		get
		{
			if (migrationContext == null)
			{
				migrationContext = new SPClaimMigrationContext((SPIisWebService)UserProfileApplication.Service);
			}
			return migrationContext;
		}
	}

	internal SqlSession SqlSession
	{
		get
		{
			if (session == null)
			{
				session = new SqlSession(SqlConnectionString);
			}
			return session;
		}
		set
		{
			if (session != null)
			{
				session.ClearPool();
				session = null;
			}
			session = value;
		}
	}

	private UserProfileApplicationMigrator()
	{
		BatchSize = 1000;
	}

	public static Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrator Create(Guid siteSubscriptionId, string connectionString, string dbSchema)
	{
		if (siteSubscriptionId == Guid.Empty)
		{
			throw new ArgumentNullException("siteSubscriptionId");
		}
		if (string.IsNullOrEmpty(connectionString))
		{
			throw new ArgumentNullException("connectionString");
		}
		SPSiteSubscription sPSiteSubscription = SPFarm.Local.SiteSubscriptions[siteSubscriptionId];
		if (sPSiteSubscription == null)
		{
			ULS.SendTraceTag(5793736u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Site subscription [Id={0}] does not exists in this farm.", siteSubscriptionId);
			throw new ArgumentException(null, "siteSubscriptionId");
		}
		SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(connectionString);
		sqlConnectionStringBuilder.ApplicationName = "UserProfileApplicationMigrator";
		Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrator userProfileApplicationMigrator = new Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrator();
		userProfileApplicationMigrator.SiteSubscription = sPSiteSubscription;
		userProfileApplicationMigrator.SqlConnectionString = sqlConnectionStringBuilder.ToString();
		userProfileApplicationMigrator.DbSchema = dbSchema;
		Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrator userProfileApplicationMigrator2 = userProfileApplicationMigrator;
		foreach (Microsoft.Office.Server.Administration.UserProfileApplication application in Microsoft.Office.Server.Administration.UserProfileService.Service.Applications)
		{
			if (application.PartitionIDs.Contains(sPSiteSubscription.Id))
			{
				userProfileApplicationMigrator2.UserProfileApplication = application;
				break;
			}
		}
		if (userProfileApplicationMigrator2.UserProfileApplication == null)
		{
			ULS.SendTraceTag(5793737u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Site subscription [Id={0}] is not associated to any UserProfileApplication in this farm.", sPSiteSubscription.Id);
			throw new InvalidOperationException();
		}
		userProfileApplicationMigrator2.UserProfileApplication.DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.All);
		return userProfileApplicationMigrator2;
	}

	public bool ConvertToPartitionedModel()
	{
		bool flag = false;
		Guid defaultPartitionId = SPServiceApplicationUtilities.DefaultPartitionId;
		Guid guid = SiteSubscription.Id;
		ULS.CorrelationStart(guid);
		ULS.CorrelationAdd("Name", "UserProfileApplicationMigrator::ConvertToPartitionedModel");
		try
		{
			ULS.SendTraceTag(5793738u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Looking for existing tenant data [Subscription Id={0}] in user profile DB.", guid);
			Microsoft.Office.Server.Administration.PartitionPropertiesCache partitionPropertiesCache = Microsoft.Office.Server.Administration.PartitionPropertiesCache.GetPartitionPropertiesCache(UserProfileApplication);
			Microsoft.Office.Server.Administration.PartitionProperties partitionProperties = partitionPropertiesCache.GetPartitionProperties(guid);
			ULS.SendTraceTag(5793739u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Importing tenant data [Subscription Id={0}] from old user profile DB into new user profile DB.", guid);
			Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.EnsureMigrationStatusTable(SqlSession);
			Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.UpdateTenantData(SqlSession, DbSchema, partitionProperties);
			ULS.SendTraceTag(5793740u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Imported tenant data [Subscription Id={0}] from old user profile DB into new user profile DB.", guid);
			ULS.SendTraceTag(5793741u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Disabling constraints to allow partition update.");
			Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.ToggleTableConstraints(SqlSession, DbSchema, enableConstraint: false);
			ULS.SendTraceTag(5793742u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Disabled constraints to allow partition update.");
			ULS.SendTraceTag(5793743u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Truncating search tables.");
			Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.TruncateSearchTables(SqlSession, DbSchema);
			ULS.SendTraceTag(5793744u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Truncated search tables.");
			ULS.SendTraceTag(7422305u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Starting Partition Update from {0} to {1}.", defaultPartitionId, guid);
			switch (Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.SetMigrationStatus(SqlSession, Microsoft.Office.Server.UserProfiles.Migration.MigrationStep.UpdatePartition, "UpdatePartition - begin", Microsoft.Office.Server.UserProfiles.Migration.MigrationStatus.Begin))
			{
			case Microsoft.Office.Server.UserProfiles.Migration.MigrationStatus.Begin:
				flag = UpdatePartition(defaultPartitionId, guid);
				if (flag)
				{
					Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.SetMigrationStatus(SqlSession, Microsoft.Office.Server.UserProfiles.Migration.MigrationStep.UpdatePartition, "UpdatePartition - complete", Microsoft.Office.Server.UserProfiles.Migration.MigrationStatus.Complete);
					ULS.SendTraceTag(7422306u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Partition Updated successfully from {0} to {1}.", defaultPartitionId, guid);
				}
				else
				{
					ULS.SendTraceTag(7422307u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Call to UpdatePartition() failed from {0} to {1}.", defaultPartitionId, guid);
				}
				break;
			case Microsoft.Office.Server.UserProfiles.Migration.MigrationStatus.Complete:
				ULS.SendTraceTag(7422336u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Partitions were already updated on a previous run from {0} to {1}.", defaultPartitionId, guid);
				flag = true;
				break;
			default:
				ULS.SendTraceTag(7422337u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Unrecognized partition update status.");
				break;
			}
			if (!flag)
			{
				ULS.SendTraceTag(7422338u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Partition was NOT updated from {0} to {1}.", defaultPartitionId, guid);
				return false;
			}
			RestorePartitionOutOfBoxData(defaultPartitionId);
			ULS.SendTraceTag(5793745u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Enabling constraints.");
			Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.ToggleTableConstraints(SqlSession, DbSchema, enableConstraint: true);
			ULS.SendTraceTag(5793746u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Enabled constraints.");
			return flag;
		}
		finally
		{
			SqlSession = null;
			ULS.CorrelationEnd();
		}
	}

	public bool ConvertAccounts(IMigrateEntityCallback entityMigrator)
	{
		return ConvertAccounts(entityMigrator, null);
	}

	public bool ConvertAccounts(IMigrateEntityCallback entityMigrator, string resultsSummaryFile)
	{
		if (entityMigrator == null)
		{
			throw new ArgumentNullException("entityMigrator");
		}
		if (!(entityMigrator is SPClaimToSharePointOnlineMigration entityMigrator2))
		{
			throw new NotSupportedException(entityMigrator.GetType().FullName);
		}
		EntityMigrator = entityMigrator2;
		Guid guid = SiteSubscription.Id;
		bool result = false;
		ULS.CorrelationStart(guid);
		ULS.CorrelationAdd("Name", "UserProfileApplicationMigrator::ConvertAccounts");
		ULS.SendTraceTag(7422339u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Starting ConvertAccounts() for partition [Id={0}].", guid);
		try
		{
			migrationEntities = new List<Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity>();
			if (!Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.DoesTenantPartitionExist(SqlSession, DbSchema, guid))
			{
				ULS.SendTraceTag(5793747u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Tenant must first be migrated to partition [Id={0}] before any accounts can be migrated.", guid);
				throw new InvalidOperationException();
			}
			if (!Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.DoMigrationStoredProceduresExist(SqlSession, DbSchema))
			{
				Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.CreateMigrationStoredProcedures(SqlSession, DbSchema);
			}
			if (ReadEntities(guid, Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntityType.User, migrationEntities) == 0)
			{
				ULS.SendTraceTag(5793748u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "There are no [{0}] profiles to migrate for partition [Id={1}].", Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntityType.User, guid);
			}
			if (ReadEntities(guid, Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntityType.SecurityGroup, migrationEntities) == 0)
			{
				ULS.SendTraceTag(5793749u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "There are no [{0}] profiles to migrate for partition [Id={1}].", Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntityType.SecurityGroup, guid);
			}
			if (migrationEntities != null && migrationEntities.Count > 0)
			{
				ConvertAccounts(guid, migrationEntities);
				result = !migrationEntities.Any((Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity item) => !item.MigrationResult.HasValue || (item.MigrationResult.HasValue && item.MigrationResult.Value == SPMigrateEntityCallbackResult.Failure) || item.MigrationException != null);
				if (!string.IsNullOrEmpty(resultsSummaryFile))
				{
					try
					{
						WriteConvertionSummaryFile(resultsSummaryFile);
					}
					catch (Exception ex)
					{
						if (SPUtility.FIsFatalException(ex))
						{
							throw;
						}
						ULS.SendTraceTag(5793750u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error writing migration results summary file [Path={0}]. Exception: {1}", resultsSummaryFile, ex);
					}
				}
			}
			else
			{
				ULS.SendTraceTag(5793751u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "There are no profiles to migrate for partition [Id={0}].", guid);
			}
		}
		finally
		{
			SqlSession = null;
			ULS.CorrelationEnd();
		}
		return result;
	}

	private void WriteConvertionSummaryFile(string resultsSummaryFile)
	{
		if (string.IsNullOrEmpty(resultsSummaryFile))
		{
			throw new ArgumentNullException("resultsSummaryFile");
		}
		if (migrationEntities == null || migrationEntities.Count == 0)
		{
			ULS.SendTraceTag(5793752u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "There are no entities that have been migrated. Nothing will be written to summary file [Path={0}].", resultsSummaryFile);
			return;
		}
		ULS.SendTraceTag(5793753u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Writing migration resuls summary to [Path={0}].", resultsSummaryFile);
		FileInfo fileInfo = new FileInfo(resultsSummaryFile);
		using (FileStream stream = fileInfo.Open(FileMode.Create, FileAccess.Write, FileShare.Read))
		{
			StreamWriter streamWriter = new StreamWriter(stream);
			streamWriter.WriteLine("Name,Key,MigratedName,MigratedKey,MigrationResult,MigrationException");
			foreach (Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity migrationEntity in migrationEntities)
			{
				streamWriter.WriteLine("{0},{1},{2},{3},{4},{5}", migrationEntity.Name, string.IsNullOrEmpty(migrationEntity.SddlEncodedSid) ? migrationEntity.Utf8EncodedSid : migrationEntity.SddlEncodedSid, migrationEntity.MigratedName, migrationEntity.MigratedSid, migrationEntity.MigrationResult.HasValue ? migrationEntity.MigrationResult.Value.ToString() : "None", migrationEntity.MigrationException);
			}
			streamWriter.Flush();
		}
		ULS.SendTraceTag(5793754u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Finished writing migration resuls summary to [Path={0}].", resultsSummaryFile);
	}

	private bool UpdatePartition(Guid oldPartitionId, Guid newPartitionId)
	{
		bool result = true;
		ULS.SendTraceTag(5793755u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Starting update of old partition [Id={0}] to new partition [Id={1}].", oldPartitionId, newPartitionId);
		List<string> partitionedTableNames = Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.GetPartitionedTableNames(SqlSession, DbSchema);
		ULS.SendTraceTag(5793756u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "There are [Count={0}] partitioned tables.", partitionedTableNames.Count);
		Stopwatch stopwatch = new Stopwatch();
		int num = 0;
		foreach (string item in partitionedTableNames)
		{
			num = checked(num + 1);
			if (item.Equals("Tenants", StringComparison.OrdinalIgnoreCase))
			{
				ULS.SendTraceTag(7422340u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "({0:00}/{1:00}) - Skipping table [Name={2}] because we explicitly touched it in UpdateTenantData().", num, partitionedTableNames.Count, item);
				continue;
			}
			try
			{
				ULS.SendTraceTag(5793757u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "({0:00}/{1:00}) - Updating table [Name={2}].", num, partitionedTableNames.Count, item);
				stopwatch.Start();
				Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.UpdatePartitionedData(SqlSession, DbSchema, item, oldPartitionId, newPartitionId);
				stopwatch.Stop();
				ULS.SendTraceTag(5793758u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "({0:00}/{1:00}) - Updated table [Name={2}] from old partition [Id={3}] to new partition [Id={4}]. Elapsed=[{5} seconds]", num, partitionedTableNames.Count, item, oldPartitionId, newPartitionId, stopwatch.Elapsed.TotalSeconds);
			}
			catch (Exception ex)
			{
				if (SPUtility.FIsFatalException(ex))
				{
					throw;
				}
				ULS.SendTraceTag(5793759u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "({0:00}/{1:00}) - Failed to update table [Name={2}] from old partition [Id={3}] to new partition [Id={4}]. Error: {5}", num, partitionedTableNames.Count, item, oldPartitionId, newPartitionId, ex);
				result = false;
			}
			stopwatch.Reset();
		}
		ULS.SendTraceTag(5793760u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Completed updating old partition [Id={0}] to new partition [Id={1}].", oldPartitionId, newPartitionId);
		return result;
	}

	private void RestorePartitionOutOfBoxData(Guid partitionId)
	{
		ULS.SendTraceTag(5793761u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Restoring OOB data for partition [Id={0}].", partitionId);
		using (TransactionalSqlSession transactionalSqlSession = TransactionalSqlSession.GetSession(SqlConnectionString))
		{
			try
			{
				Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.AddDefaultPartitionData(transactionalSqlSession, DbSchema);
				transactionalSqlSession.Commit();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(5793762u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error adding OOB data for partition [Id={0}]. Exception: {1}", partitionId, ex);
				try
				{
					transactionalSqlSession.Rollback();
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(5793763u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Error rolling back OOB data for partition [Id={0}]. Exception: {1}", partitionId, ex2);
				}
				throw;
			}
		}
		ULS.SendTraceTag(5793792u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Completed restoring OOB data for partition [Id={0}].", partitionId);
	}

	private int ReadEntities(Guid partitionId, Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntityType entityType, List<Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity> entities)
	{
		if (entities == null)
		{
			entities = new List<Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity>();
		}
		ULS.SendTraceTag(5793793u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Getting list of [{0}] entities to migrate for tenant in partition [Id={1}].", entityType, partitionId);
		int num = 0;
		num = ((entityType != Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntityType.User) ? Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.GetUserProfileGroups(SqlSession, DbSchema, partitionId, entities) : Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.GetUserProfileUsers(SqlSession, DbSchema, partitionId, entities));
		ULS.SendTraceTag(5793794u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Completed getting list of [{0}] entities [Count={1}] to migrate for tenant in partition [Id={2}].", entityType, num, partitionId);
		return num;
	}

	private void ConvertAccounts(Guid partitionId, List<Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity> entities)
	{
		IEnumerator<Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity> entityEnumerator = entities.GetEnumerator();
		IEnumerator<Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity> entityEnumerator2 = entities.GetEnumerator();
		int num = 0;
		while (num < entities.Count)
		{
			ULS.SendTraceTag(5793795u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Starting account conversion [StartIndex={0}, TotalEntities={1}, TargetSuccessCount={2}].", num, entities.Count, BatchSize);
			int num2 = ConvertEntities(entityEnumerator, BatchSize);
			num = checked(num + num2);
			MigrateEntities(partitionId, entityEnumerator2);
		}
	}

	private int ConvertEntities(IEnumerator<Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity> entityEnumerator, int requiredSuccessCount)
	{
		if (entityEnumerator == null)
		{
			throw new ArgumentNullException("entityEnumerator");
		}
		if (requiredSuccessCount < 1)
		{
			throw new ArgumentOutOfRangeException("requiredSuccessCount");
		}
		int num = 0;
		int num2 = 0;
		checked
		{
			while (entityEnumerator.MoveNext())
			{
				Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity current = entityEnumerator.Current;
				SPMigrateEntityCallbackResult sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Failure;
				try
				{
					ULS.SendTraceTag(5793796u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Starting convertion of {0}.", current.ToLogValue());
					sPMigrateEntityCallbackResult = EntityMigrator.ConvertEntity(MigrationContext, current.MigrationEntity);
					if (sPMigrateEntityCallbackResult == SPMigrateEntityCallbackResult.Failure && current.EntityType == Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntityType.SecurityGroup)
					{
						ULS.SendTraceTag(5793797u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Convertion of {0} failed. Checking already migrated case for security group.", current.ToLogValue());
						SPMigrationEntity sPMigrationEntity = current.CreateRoleManagerEntityForMigrationTest();
						ULS.SendTraceTag(5793798u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Trying convertion of {0} with test value [NameClaim={1}].", current.ToLogValue(), sPMigrationEntity.NameClaim.ToEncodedString());
						SPMigrateEntityCallbackResult sPMigrateEntityCallbackResult2 = EntityMigrator.ConvertEntity(MigrationContext, sPMigrationEntity);
						if (sPMigrateEntityCallbackResult2 == SPMigrateEntityCallbackResult.AlreadyMigrated)
						{
							ULS.SendTraceTag(5793799u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Convertion of {0} with test value [NameClaim={1}] succeeded. This security group has already been migrated.", current.ToLogValue(), sPMigrationEntity.NameClaim.ToEncodedString());
							sPMigrateEntityCallbackResult = sPMigrateEntityCallbackResult2;
						}
					}
					current.MigrationResult = sPMigrateEntityCallbackResult;
				}
				catch (Exception ex)
				{
					if (SPUtility.FIsFatalException(ex))
					{
						throw;
					}
					ULS.SendTraceTag(5793800u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception encountered when trying to convert {0}: {1}", current.ToLogValue(), ex);
					current.MigrationException = ex;
					current.MigrationResult = SPMigrateEntityCallbackResult.Failure;
					continue;
				}
				finally
				{
					num++;
				}
				switch (sPMigrateEntityCallbackResult)
				{
				case SPMigrateEntityCallbackResult.Success:
					ULS.SendTraceTag(5793801u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Successfully converted {0} to [MigratedName={1},MigratedSid={2}].", current.ToLogValue(), current.MigratedName, current.MigratedSid);
					num2++;
					break;
				case SPMigrateEntityCallbackResult.Failure:
					ULS.SendTraceTag(5793802u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Failed to convert {0}. Check the mapping list and ensure that this account exists there and has appropriate values.", current.ToLogValue());
					break;
				default:
					ULS.SendTraceTag(5793803u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0} was not converted. Either it was previously migrated or it's listed in the skip list. Actual Result=[{1}]", current.ToLogValue(), sPMigrateEntityCallbackResult);
					break;
				}
				if (num2 == requiredSuccessCount)
				{
					break;
				}
			}
			ULS.SendTraceTag(5793804u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Current batch conversion success rate: {0}/{1}", num2, num);
			return num;
		}
	}

	private void MigrateEntities(Guid partitionId, IEnumerator<Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity> entityEnumerator)
	{
		if (entityEnumerator == null)
		{
			throw new ArgumentNullException("entityEnumerator");
		}
		if (entityEnumerator.Current == null)
		{
			entityEnumerator.MoveNext();
		}
		List<Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity> list = new List<Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity>();
		Stopwatch stopwatch = new Stopwatch();
		int num = 0;
		try
		{
			do
			{
				Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity current = entityEnumerator.Current;
				if (!current.MigrationResult.HasValue)
				{
					break;
				}
				if (current.MigrationResult.Value == SPMigrateEntityCallbackResult.Success)
				{
					list.Add(current);
				}
			}
			while (entityEnumerator.MoveNext());
			if (list.Count != 0)
			{
				num = list.Count;
				ULS.SendTraceTag(5793805u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Starting migration of [Count={0}] entities for partition [Id={1}].", num, partitionId);
				stopwatch.Start();
				Microsoft.Office.Server.UserProfiles.Migration.MigrationSqlHelper.MigrateAccounts(SqlSession, DbSchema, partitionId, list);
				stopwatch.Stop();
				double num2 = (double)num / stopwatch.Elapsed.TotalSeconds;
				ULS.SendTraceTag(5793806u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Completed migration of [Count={0}] entities for partition [Id={1}]. Elapsed=[{3} seconds]. Average=[{2:0.00} entities/s]", num, partitionId, num2, stopwatch.Elapsed.TotalSeconds);
			}
		}
		catch (Exception ex)
		{
			Exception ex2 = ex;
			if (SPUtility.FIsFatalException(ex2))
			{
				throw;
			}
			list.ForEach(delegate(Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntity item)
			{
				item.MigrationException = ex2;
			});
			stopwatch.Stop();
			ULS.SendTraceTag(5793807u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Failed to migrate current entities batch [Count={0}] for partition [Id={1}]. Elapsed=[{2} seconds]. Error: {3}", num, partitionId, stopwatch.Elapsed.TotalSeconds, ex2);
		}
	}
}
