using System;
using System.Collections;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Data.SqlTypes;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

[Guid("EAED4039-38AE-47cf-9495-E76281ABBEE4")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
internal class SPSiteDeletionJobDefinition : SPContentDatabaseJobDefinition
{
	internal enum SiteDeletionFields
	{
		Min = 0,
		DeletionId = 0,
		SiteId = 1,
		DeletionTime = 2,
		DeleteIsForMigration = 3,
		MaxPreVersion = 3,
		Max = 4
	}

	internal const string DefaultName = "job-site-deletion";

	private const long c_ExpiredTimePropertyValueTicks = 599266080000000000L;

	public override string DisplayName => SPResource.GetString("TimerJobTitleSiteDeletion");

	public override bool EnableBackup => true;

	public SPSiteDeletionJobDefinition()
	{
	}

	public SPSiteDeletionJobDefinition(string name, SPWebApplication webApplication)
		: base(name, webApplication)
	{
	}

	public override void Execute(SPContentDatabase db, SPJobState jobState)
	{
		if (db.IsReadOnly)
		{
			return;
		}
		if (!db.AcquireUnsafeHighActivityLock("SiteDeletionJob"))
		{
			ULS.SendTraceTag(5326933u, ULSCat.msoulscat_WSS_Health, ULSTraceLevel.Medium, "Skipping SiteDeletion job for database {0} because it was unable to acquire HighActivityLock.", db.Name);
			return;
		}
		try
		{
			DateTime dateTime = (DateTime)SqlDateTime.MinValue;
			long deletionId = 0L;
			bool isSiteRestoreCapable = db.IsSiteRestoreCapable;
			int recycleBinRetentionPeriod = db.WebApplication.RecycleBinRetentionPeriod;
			while (true)
			{
				ArrayList siteDeletionBatch = GetSiteDeletionBatch(db, dateTime, deletionId);
				if (siteDeletionBatch == null || siteDeletionBatch.Count == 0)
				{
					break;
				}
				for (int i = 0; i < siteDeletionBatch.Count; i++)
				{
					object[] array = (object[])siteDeletionBatch[i];
					deletionId = (long)array[0];
					Guid siteId = (Guid)array[1];
					if (isSiteRestoreCapable)
					{
						dateTime = (DateTime)array[2];
					}
					bool deleteIsForMigration = false;
					if (db.SupportsReadDeleteIsForMigration)
					{
						deleteIsForMigration = Convert.ToBoolean(array[3], CultureInfo.InvariantCulture);
					}
					if (DateTime.Compare(dateTime.AddDays(recycleBinRetentionPeriod), DateTime.UtcNow) > 0)
					{
						return;
					}
					if (base.Schedule != null && (base.Schedule is SPSecondSchedule || base.Schedule is SPMinuteSchedule || base.Schedule is SPHourlySchedule || base.Schedule is SPDailySchedule) && dateTime.Ticks != 599266080000000000L && DateTime.Compare(dateTime.AddDays(recycleBinRetentionPeriod + 3), DateTime.UtcNow) < 0)
					{
						TimeSpan timeSpan = DateTime.UtcNow.Subtract(dateTime);
						ULS.SendTraceTag(7899357u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Processing gradual delete of site (Id = {0}, DBName = {1}, Age in Days = {2}) at least 3 days after it should already have been deleted. Please investigate.", siteId.ToString(), db.Name, timeSpan.Days.ToString(CultureInfo.InvariantCulture));
					}
					DeleteSite(db, siteId, deletionId, deleteIsForMigration);
					SPApp.SuperuserUninstallEntireSite(siteId, db.SqlSession, db.Id);
					if (jobState.ShouldStop)
					{
						return;
					}
				}
			}
		}
		finally
		{
			db.ReleaseUnsafeHighActivityLock("SiteDeletionJob");
		}
	}

	private static ArrayList GetSiteDeletionBatch(SPContentDatabase db, DateTime deletionTime, long deletionId)
	{
		ArrayList arrayList = null;
		long? deletionId2 = deletionId;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetSiteDeletionBatch(deletionTime, deletionId2);
		using SqlDataReader sqlDataReader = db.SqlSession.ExecuteReader(sPSqlCommand);
		arrayList = new ArrayList();
		while (sqlDataReader.Read())
		{
			object[] array = new object[sqlDataReader.FieldCount];
			sqlDataReader.GetValues(array);
			arrayList.Add(array);
		}
		return arrayList;
	}

	private static void DeleteSite(SPContentDatabase db, Guid siteId, long deletionId, bool deleteIsForMigration)
	{
		ULS.SendTraceTag(1647718451u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Currently deleting the site (ID = {0}) that was scheduled for deletion.", siteId.ToString());
		if (db.WebApplication != null)
		{
			db.DatabaseExtensions.ExecuteForAllExtensions(delegate(SPContentDatabaseExtension extension)
			{
				extension.PreSiteDelete(siteId, db.Id, db.WebApplication.Id, gradualDelete: true, deleteIsForMigration);
			});
		}
		SPStoredProceduresContent.tvpArrayOfStrings ExtensionDeleteSprocs;
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_DeleteSiteCoreAsync(siteId, deletionId, out ExtensionDeleteSprocs))
		{
			foreach (SPContentDatabaseExtension item in (IEnumerable<SPContentDatabaseExtension>)db.DatabaseExtensions)
			{
				if (!string.IsNullOrEmpty(item.SiteDeletionStoredProcedureName))
				{
					ExtensionDeleteSprocs.Add(item.SiteDeletionStoredProcedureName);
				}
			}
			bool bindRequestGuid = db.SqlSession.BindRequestGuid;
			try
			{
				db.SqlSession.BindRequestGuid = db.SupportsDeferSiteDeleteEvent;
				db.SqlSession.ExecuteNonQuery(sPSqlCommand);
			}
			finally
			{
				db.SqlSession.BindRequestGuid = bindRequestGuid;
			}
			switch (sPSqlCommand.ReturnValue)
			{
			case 2:
			case 212:
				return;
			}
		}
		db.ConfigurationDatabase.RemoveSite(siteId, db.Id);
	}
}
