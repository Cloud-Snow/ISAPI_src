using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Data.SqlClient;
using System.Data.SqlTypes;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities.Security;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Contains methods and properties used to manipulate social rating data. </summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SocialRatingManager : SocialDataManager
{
	private const int RatingConversionFactor = 20;

	internal const int NormalizationFactor = 20;

	internal const int MaximumRating = 5;

	private const int MinimumRating = 1;

	private Guid AverageRatingFieldId = new Guid("{5a14d1ab-1513-48c7-97b3-657a5ba6c742}");

	private Guid RatingCountFieldId = new Guid("{b1996002-9167-45e5-a4df-b2c41c6723c7}");

	public SocialRatingManager()
	{
	}

	/// <summary>Constructs a SocialRatingManager object from a specified <see cref="T:Microsoft.SharePoint.SPServiceContext" /> object.</summary>
	/// <param name="serviceContext"></param>
	public SocialRatingManager(SPServiceContext serviceContext)
		: base(serviceContext)
	{
	}

	internal SocialRatingManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
		: base(userProfileApplicationProxy, partitionID)
	{
	}

	internal SocialRating[] GetRatings(DateTime startTime, DateTime endTime)
	{
		return GetRatings(startTime, endTime, 0, 0);
	}

	internal SocialRating[] GetRatings(DateTime startTime, DateTime endTime, int maximumItemsToReturn)
	{
		return GetRatings(startTime, endTime, maximumItemsToReturn, 0);
	}

	internal SocialRating[] GetRatings(DateTime startTime, DateTime endTime, int maximumItemsToReturn, int startIndex)
	{
		if (maximumItemsToReturn < 0 || maximumItemsToReturn > 2000)
		{
			throw new ArgumentOutOfRangeException("maximumItemsToReturn");
		}
		List<Uri> list = new List<Uri>();
		List<long> list2 = new List<long>();
		List<DateTime> list3 = new List<DateTime>();
		List<int> list4 = new List<int>();
		List<string> list5 = new List<string>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_GetByTime"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@startTime", SqlDbType.DateTime).Value = startTime;
			sqlCommand.Parameters.Add("@endTime", SqlDbType.DateTime).Value = endTime;
			if (startIndex > 0)
			{
				sqlCommand.Parameters.Add("@skip", SqlDbType.Int).Value = startIndex;
			}
			if (maximumItemsToReturn > 0)
			{
				sqlCommand.Parameters.Add("@max", SqlDbType.Int).Value = maximumItemsToReturn;
			}
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("Url");
				int ordinal2 = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal3 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal4 = sqlDataReader.GetOrdinal("Rating");
				int ordinal5 = sqlDataReader.GetOrdinal("Title");
				while (sqlDataReader.Read())
				{
					list.Add(Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal))));
					list2.Add(sqlDataReader.GetInt64(ordinal2));
					list3.Add(sqlDataReader.GetDateTime(ordinal3));
					list4.Add(sqlDataReader.GetInt32(ordinal4));
					list5.Add(sqlDataReader.IsDBNull(ordinal5) ? null : sqlDataReader.GetString(ordinal5));
				}
			}
		}
		List<SocialRating> list6 = new List<SocialRating>();
		if (list2.Count > 0)
		{
			List<UserProfile> bulkUserProfiles = GetBulkUserProfiles(list2);
			for (int i = 0; i < bulkUserProfiles.Count; i = checked(i + 1))
			{
				if (bulkUserProfiles[i] == null)
				{
					ULS.SendTraceTag(1681221222u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "UserProfile not found for Recordid: {0}", list2[i]);
				}
				else
				{
					SocialRating item = new SocialRating(this, bulkUserProfiles[i], list[i], list3[i], list4[i], list5[i]);
					list6.Add(item);
				}
			}
		}
		return list6.ToArray();
	}

	internal SocialRating[] GetRatingsForReplication(UserProfile owner)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		if (owner == null)
		{
			throw new ArgumentNullException("owner");
		}
		List<Uri> list = new List<Uri>();
		List<long> list2 = new List<long>();
		List<DateTime> list3 = new List<DateTime>();
		List<int> list4 = new List<int>();
		List<string> list5 = new List<string>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_GetForReplicationByUser"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = owner.RecordId;
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("Url");
				int ordinal2 = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal3 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal4 = sqlDataReader.GetOrdinal("Rating");
				int ordinal5 = sqlDataReader.GetOrdinal("Title");
				while (sqlDataReader.Read())
				{
					list.Add(Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal))));
					list2.Add(sqlDataReader.GetInt64(ordinal2));
					list3.Add(sqlDataReader.GetDateTime(ordinal3));
					list4.Add(sqlDataReader.GetInt32(ordinal4));
					list5.Add(sqlDataReader.IsDBNull(ordinal5) ? null : sqlDataReader.GetString(ordinal5));
				}
			}
		}
		List<SocialRating> list6 = new List<SocialRating>();
		if (list2.Count > 0)
		{
			List<UserProfile> bulkUserProfiles = GetBulkUserProfiles(list2);
			for (int i = 0; i < bulkUserProfiles.Count; i = checked(i + 1))
			{
				if (bulkUserProfiles[i] == null)
				{
					ULS.SendTraceTag(1714973036u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "UserProfile not found for Recordid: {0}", list2[i]);
				}
				else
				{
					SocialRating item = new SocialRating(this, bulkUserProfiles[i], list[i], list3[i], list4[i], list5[i]);
					list6.Add(item);
				}
			}
		}
		return list6.ToArray();
	}

	internal SocialRating[] GetRatingsForReplication(DateTime startTime, DateTime endTime)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		List<Uri> list = new List<Uri>();
		List<long> list2 = new List<long>();
		List<DateTime> list3 = new List<DateTime>();
		List<int> list4 = new List<int>();
		List<string> list5 = new List<string>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_GetForReplicationByTime"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@startTime", SqlDbType.DateTime).Value = startTime;
			sqlCommand.Parameters.Add("@endTime", SqlDbType.DateTime).Value = endTime;
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("Url");
				int ordinal2 = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal3 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal4 = sqlDataReader.GetOrdinal("Rating");
				int ordinal5 = sqlDataReader.GetOrdinal("Title");
				while (sqlDataReader.Read())
				{
					list.Add(Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal))));
					list2.Add(sqlDataReader.GetInt64(ordinal2));
					list3.Add(sqlDataReader.GetDateTime(ordinal3));
					list4.Add(sqlDataReader.GetInt32(ordinal4));
					list5.Add(sqlDataReader.IsDBNull(ordinal5) ? null : sqlDataReader.GetString(ordinal5));
				}
			}
		}
		List<SocialRating> list6 = new List<SocialRating>();
		if (list2.Count > 0)
		{
			List<UserProfile> bulkUserProfiles = GetBulkUserProfiles(list2);
			for (int i = 0; i < bulkUserProfiles.Count; i = checked(i + 1))
			{
				if (bulkUserProfiles[i] == null)
				{
					ULS.SendTraceTag(1714973041u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "UserProfile not found for Recordid: {0}", list2[i]);
				}
				else
				{
					SocialRating item = new SocialRating(this, bulkUserProfiles[i], list[i], list3[i], list4[i], list5[i]);
					list6.Add(item);
				}
			}
		}
		return list6.ToArray();
	}

	internal DeletedSocialRating[] GetDeletedRatings(DateTime startTime, DateTime endTime)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		List<long> list = new List<long>();
		List<Uri> list2 = new List<Uri>();
		List<DateTime> list3 = new List<DateTime>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_GetDeletes"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@startTime", SqlDbType.DateTime).Value = startTime;
			sqlCommand.Parameters.Add("@endTime", SqlDbType.DateTime).Value = endTime;
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal2 = sqlDataReader.GetOrdinal("Url");
				int ordinal3 = sqlDataReader.GetOrdinal("DeletedTime");
				while (sqlDataReader.Read())
				{
					list.Add(sqlDataReader.GetInt64(ordinal));
					list2.Add(Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal2))));
					list3.Add(sqlDataReader.GetDateTime(ordinal3));
				}
			}
		}
		List<DeletedSocialRating> list4 = new List<DeletedSocialRating>();
		if (list.Count > 0)
		{
			List<UserProfile> bulkUserProfiles = GetBulkUserProfiles(list);
			for (int i = 0; i < bulkUserProfiles.Count; i = checked(i + 1))
			{
				if (bulkUserProfiles[i] == null)
				{
					ULS.SendTraceTag(1714973045u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "UserProfile not found for Recordid: {0}", list[i]);
				}
				else
				{
					list4.Add(new DeletedSocialRating(bulkUserProfiles[i], list2[i], list3[i]));
				}
			}
		}
		return list4.ToArray();
	}

	internal void ReplicateLiveRating(SocialRating liveRating)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		if (liveRating == null)
		{
			throw new ArgumentNullException("liveRating");
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_ReplicateForLive");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = liveRating.Owner.RecordId;
		sqlCommand.Parameters.Add("@userID", SqlDbType.UniqueIdentifier).Value = liveRating.Owner.ID;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = liveRating.Url.AbsoluteUri;
		sqlCommand.Parameters.Add("@rating", SqlDbType.Int).Value = checked(liveRating.Rating * 20);
		sqlCommand.Parameters.Add("@lastModifiedTime", SqlDbType.DateTime).Value = liveRating.LastModifiedTime;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	internal void ReplicateDeletedRating(DeletedSocialRating deletedRating)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		if (deletedRating == null)
		{
			throw new ArgumentNullException("deletedRating");
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_ReplicateForDelete");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = deletedRating.Owner.RecordId;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = deletedRating.Url.AbsoluteUri;
		sqlCommand.Parameters.Add("@deletedTime", SqlDbType.DateTime).Value = deletedRating.DeletedTime;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	internal SocialRatingAverage[] GetRatingAveragesForUpdate(DateTime lastRunTime, long lastAverageID, int batchSize)
	{
		if (lastRunTime == DateTime.MinValue.ToUniversalTime())
		{
			lastRunTime = (DateTime)SqlDateTime.MinValue;
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_GetRatingsForUpdate");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@lastUpdateTime", SqlDbType.DateTime).Value = lastRunTime;
		sqlCommand.Parameters.Add("@lastAverageID", SqlDbType.BigInt).Value = lastAverageID;
		sqlCommand.Parameters.Add("@batchSize", SqlDbType.Int).Value = batchSize;
		using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
		List<SocialRatingAverage> list = new List<SocialRatingAverage>();
		if (sqlDataReader.HasRows)
		{
			int ordinal = sqlDataReader.GetOrdinal("Url");
			int ordinal2 = sqlDataReader.GetOrdinal("ComputedTime");
			int ordinal3 = sqlDataReader.GetOrdinal("RatingCount");
			int ordinal4 = sqlDataReader.GetOrdinal("AvgRating");
			int ordinal5 = sqlDataReader.GetOrdinal("AverageID");
			while (sqlDataReader.Read())
			{
				SocialRatingAverage item = new SocialRatingAverage(this, Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal))), (float)sqlDataReader.GetDouble(ordinal4), sqlDataReader.GetInt64(ordinal3), sqlDataReader.GetDateTime(ordinal2), sqlDataReader.GetInt64(ordinal5));
				list.Add(item);
			}
		}
		return list.ToArray();
	}

	internal void GetLastAverageSyncData(out DateTime lastSyncTime, out long lastAverageID)
	{
		lastSyncTime = (DateTime)SqlDateTime.MinValue;
		lastAverageID = long.MinValue;
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_GetLastAverageSyncTime");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@farmID", SqlDbType.UniqueIdentifier).Value = base.UserProfileApplicationProxy.Farm.Id;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@lastSyncTime", SqlDbType.DateTime);
		sqlParameter.Direction = ParameterDirection.Output;
		sqlParameter.IsNullable = true;
		SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@lastAverageID", SqlDbType.BigInt);
		sqlParameter2.Direction = ParameterDirection.Output;
		sqlParameter2.IsNullable = true;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
		if (sqlParameter.Value != null && sqlParameter.Value != DBNull.Value)
		{
			lastSyncTime = (DateTime)sqlParameter.Value;
		}
		if (sqlParameter2.Value != null && sqlParameter2.Value != DBNull.Value)
		{
			lastAverageID = (long)sqlParameter2.Value;
		}
	}

	internal void SetLastAverageSyncData(DateTime lastSyncTime, long lastAverageID)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_SetLastAverageSyncTime");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@farmID", SqlDbType.UniqueIdentifier).Value = base.UserProfileApplicationProxy.Farm.Id;
		sqlCommand.Parameters.Add("@lastSyncTime", SqlDbType.DateTime).Value = lastSyncTime;
		sqlCommand.Parameters.Add("@lastAverageID", SqlDbType.BigInt).Value = lastAverageID;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	internal void PropagateRating(SocialRatingAverage ratingAverage)
	{
		string ratingUrl = ratingAverage.Url.ToString();
		if (ratingAverage == null)
		{
			return;
		}
		ULS.SendTraceTag(3487128u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Monitorable, "RatingSync: Propagating rating for URL: {0}.", ratingUrl);
		try
		{
			using SPSite sPSite = new SPSite(ratingUrl);
			if (sPSite.IsReadLocked || sPSite.ReadOnly || (sPSite.ContentDatabase != null && sPSite.ContentDatabase.IsReadOnly))
			{
				ULS.SendTraceTag(3487129u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "RatingSync: Skipping this item {0} since site {1} or Content DB {2} is in readonly state.", ratingUrl, sPSite.Url, sPSite.ContentDatabase.Name);
				return;
			}
			SPServiceContext context = SPServiceContext.GetContext(sPSite);
			Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(context);
			Guid guid = rawPartitionID;
			if (guid != ratingAverage.Manager.PartitionID)
			{
				ULS.SendTraceTag(1680896616u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "RatingSync: Skipping this item {0} from other partition {1}.", ratingUrl, guid);
				return;
			}
			using SPWeb web = sPSite.OpenWeb();
			SPListItem item = null;
			try
			{
				item = GetListItemFromRatingUrl(web, ratingUrl);
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(3487130u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "RatingSync: Error getting the item {0}: {1}", ratingUrl, ex.ToString());
			}
			catch (SPException ex2)
			{
				ULS.SendTraceTag(3487131u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "RatingSync: Error getting the item {0}: {1}", ratingUrl, ex2.ToString());
			}
			if (item == null)
			{
				ULS.SendTraceTag(1680896617u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "RatingSync: Could not find item {0}. Skipping this item.", ratingUrl);
				return;
			}
			SecurityUtilities.RunWithAllowUnsafeUpdates(web, delegate
			{
				try
				{
					item[AverageRatingFieldId] = ratingAverage.Average;
				}
				catch (ArgumentException)
				{
				}
				try
				{
					item[RatingCountFieldId] = ratingAverage.Count;
				}
				catch (ArgumentException)
				{
				}
				item.SystemUpdate(incrementListItemVersion: false);
				ULS.SendTraceTag(3487132u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Monitorable, "RatingSync: Succeeded in propagating rating for URL: {0}.", ratingUrl);
			});
		}
		catch (FileNotFoundException ex3)
		{
			ULS.SendTraceTag(3487133u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "RatingSync: FileNotFoundException encountered processing {0}. This means that the Web App is down; not related to the sync. Exception:{1}.", ratingUrl, ex3.ToString());
		}
		catch (COMException ex4)
		{
			ULS.SendTraceTag(3487134u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "RatingSync: COMException encountered processing {0}. This means that the Content DB is read-only; not related to the sync. Exception:{1}.", ratingUrl, ex4.ToString());
		}
		catch (UnauthorizedAccessException ex5)
		{
			ULS.SendTraceTag(3487135u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "RatingSync: UnauthorizedAccessException encountered processing {0}. This usually means that the Site is read-only. Exception:{1}.", ratingUrl, ex5.ToString());
		}
		catch (Exception ex6)
		{
			ULS.SendTraceTag(1680896618u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "RatingSync: Unexpected exception processing {0}. Exception:{1}.", ratingUrl, ex6.ToString());
		}
	}

	internal static void ValidateRating(int rating)
	{
		if (5 < rating || 1 > rating)
		{
			throw new ArgumentOutOfRangeException("rating");
		}
	}

	internal DateTime RefreshAverages(DateTime lastRunTime)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_RefreshAverages");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@lastRunTime", SqlDbType.DateTime).Value = lastRunTime;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@currentRefreshTime", SqlDbType.DateTime);
		sqlParameter.Direction = ParameterDirection.Output;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
		DateTime result = (DateTime)SqlDateTime.MinValue;
		if (sqlParameter.Value != DBNull.Value && sqlParameter.Value != null)
		{
			result = (DateTime)sqlParameter.Value;
		}
		return result;
	}

	/// <summary>Retrieves all of the ratings submitted by the specified user.</summary>
	/// <param name="user"></param>
	public SocialRating[] GetRatings(UserProfile user)
	{
		if (user == null)
		{
			throw new ArgumentNullException("user");
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_GetForUser");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = user.RecordId;
		using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
		List<SocialRating> list = new List<SocialRating>();
		if (sqlDataReader.HasRows)
		{
			int ordinal = sqlDataReader.GetOrdinal("Url");
			int ordinal2 = sqlDataReader.GetOrdinal("LastModifiedTime");
			int ordinal3 = sqlDataReader.GetOrdinal("Rating");
			int ordinal4 = sqlDataReader.GetOrdinal("Title");
			while (sqlDataReader.Read())
			{
				SocialRating item = new SocialRating(this, user, Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal))), sqlDataReader.GetDateTime(ordinal2), sqlDataReader.GetInt32(ordinal3), sqlDataReader.IsDBNull(ordinal4) ? null : sqlDataReader.GetString(ordinal4));
				list.Add(item);
			}
		}
		if (!user.IsSelf)
		{
			list = SecurityTrim(list);
		}
		return list.ToArray();
	}

	/// <summary>Retrieves all of the ratings for the specified URL.</summary>
	/// <param name="url"></param>
	public SocialRating[] GetRatings(Uri url)
	{
		return GetRatingsOnUrl(url).ToArray();
	}

	internal IEnumerable<SocialRating> GetRatingsOnUrl(Uri url, bool bypassSecurityTrimming = false)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		return new Microsoft.Office.Server.SocialData.SocialRatingsForURLCollection(url, this, bypassSecurityTrimming);
	}

	internal List<SocialRating> GetRatingsOnUrl(Uri url, long lastUserID, out bool hasMoreData, bool bypassSecurityTrimming = false)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		if (lastUserID < 0)
		{
			throw new ArgumentNullException("lastUserID");
		}
		List<long> list = new List<long>();
		List<DateTime> list2 = new List<DateTime>();
		List<int> list3 = new List<int>();
		List<string> list4 = new List<string>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_GetForUrl"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
			sqlCommand.Parameters.Add("@lastUserId", SqlDbType.BigInt).Value = lastUserID;
			sqlCommand.Parameters.Add("@rowcount", SqlDbType.Int).Value = 1000;
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal2 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal3 = sqlDataReader.GetOrdinal("Rating");
				int ordinal4 = sqlDataReader.GetOrdinal("Title");
				while (sqlDataReader.Read())
				{
					list.Add(sqlDataReader.GetInt64(ordinal));
					list2.Add(sqlDataReader.GetDateTime(ordinal2));
					list3.Add(sqlDataReader.GetInt32(ordinal3));
					list4.Add(sqlDataReader.IsDBNull(ordinal4) ? null : sqlDataReader.GetString(ordinal4));
				}
			}
		}
		if (list.Count == 1000)
		{
			hasMoreData = true;
		}
		else
		{
			hasMoreData = false;
		}
		List<SocialRating> list5 = new List<SocialRating>();
		if (list.Count > 0)
		{
			List<UserProfile> bulkUserProfiles = GetBulkUserProfiles(list);
			for (int i = 0; i < bulkUserProfiles.Count; i = checked(i + 1))
			{
				if (bulkUserProfiles[i] == null)
				{
					ULS.SendTraceTag(1701851510u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "UserProfile not found for Recordid: {0}", list[i]);
				}
				else
				{
					SocialRating item = new SocialRating(this, bulkUserProfiles[i], url, list2[i], list3[i], list4[i]);
					list5.Add(item);
				}
			}
		}
		if (!bypassSecurityTrimming)
		{
			list5 = SecurityTrim(list5);
		}
		return list5;
	}

	/// <summary>Retrieves the total number of ratings submitted for the specified URL.</summary>
	/// <param name="url"></param>
	public int GetCount(Uri url)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_Count");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@count", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.Output;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
		int result = 0;
		if (sqlParameter.Value != null && sqlParameter.Value != DBNull.Value)
		{
			result = (int)sqlParameter.Value;
		}
		return result;
	}

	/// <summary>Retrieves the rating submitted by the current user for the specified URL.</summary>
	/// <param name="url"></param>
	public SocialRating GetRating(Uri url)
	{
		UserProfile currentUserProfile = GetCurrentUserProfile();
		if (currentUserProfile == null)
		{
			throw new UnauthorizedAccessException();
		}
		return GetRating(currentUserProfile, url);
	}

	/// <summary>Retrieves the rating submitted by the specified user for the specified URL.</summary>
	/// <param name="user"></param>
	/// <param name="url"></param>
	public SocialRating GetRating(UserProfile user, Uri url)
	{
		ULS.SendTraceTag(6137442u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Monitorable, "GetRating of a user from Social DB for the item: {0}.", url);
		if (user == null)
		{
			throw new ArgumentNullException("user");
		}
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_Get");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = user.RecordId;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@rating", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.Output;
		SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@lastModifiedTime", SqlDbType.DateTime);
		sqlParameter2.Direction = ParameterDirection.Output;
		SqlParameter sqlParameter3 = sqlCommand.Parameters.Add("@title", SqlDbType.NVarChar, 500);
		sqlParameter3.Direction = ParameterDirection.Output;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
		int rating = -1;
		if (sqlParameter.Value != null && sqlParameter.Value != DBNull.Value)
		{
			rating = (int)sqlParameter.Value;
		}
		DateTime lastModifiedTime = DateTime.MinValue;
		if (sqlParameter2.Value != null && sqlParameter2.Value != DBNull.Value)
		{
			lastModifiedTime = (DateTime)sqlParameter2.Value;
		}
		string title = null;
		if (sqlParameter3.Value != null && sqlParameter3.Value != DBNull.Value)
		{
			title = (string)sqlParameter3.Value;
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(url);
		SocialRating socialRating = new SocialRating(this, user, url, lastModifiedTime, rating, title);
		if (!user.IsSelf)
		{
			socialRating = SecurityTrim(socialRating);
		}
		return socialRating;
	}

	/// <summary>Creates a rating with the specified value, on a scale of 0-5, for the specified URL.</summary>
	/// <returns>Returns the <see cref="T:System.DateTime" /> representing the time when the rating was set.</returns>
	/// <param name="url"></param>
	/// <param name="rating"></param>
	public DateTime SetRating(Uri url, int rating)
	{
		return SetRating(url, rating, null, null);
	}

	/// <summary>Creates a rating with the specified value, on a scale of 0-5, for the specified URL. </summary>
	/// <returns>Returns the <see cref="T:System.DateTime" /> representing the time when the rating was set.</returns>
	/// <param name="url"></param>
	/// <param name="rating"></param>
	/// <param name="title"></param>
	public DateTime SetRating(Uri url, int rating, string title)
	{
		return SetRating(url, rating, title, null);
	}

	/// <summary>Creates a rating with the specified value, on a scale of 0-5, for the specified URL.</summary>
	/// <returns>Returns the <see cref="T:System.DateTime" /> representing the time when the rating was set.</returns>
	/// <param name="url"></param>
	/// <param name="rating"></param>
	/// <param name="analysisData">A <see cref="T:Microsoft.Office.Server.SocialData.FeedbackData" /> object that provides additional data for logging in the analysis pipeline.</param>
	public DateTime SetRating(Uri url, int rating, FeedbackData analysisData)
	{
		return SetRating(url, rating, null, analysisData);
	}

	/// <summary>Creates a rating with the specified value, on a scale of 0-5, for the specified URL.</summary>
	/// <returns>Returns the <see cref="T:System.DateTime" /> representing the time when the rating was set.</returns>
	/// <param name="url"></param>
	/// <param name="rating"></param>
	/// <param name="title"></param>
	/// <param name="analysisData">A FeedbackData object that provides additional data for logging in the analysis pipeline.</param>
	public DateTime SetRating(Uri url, int rating, string title, FeedbackData analysisData)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		UserProfile currentUserProfile = GetCurrentUserProfile();
		if (currentUserProfile == null)
		{
			throw new UnauthorizedAccessException();
		}
		ValidateRating(rating);
		DateTime result = DateTime.MinValue;
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		string text = url.ToString();
		if (SPContext.Current == null)
		{
			ULS.SendTraceTag(6137443u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "SetRating: SPContext is null while rating item: {0}", text);
			throw new InvalidOperationException();
		}
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DeprecateSocialRatings))
		{
			SetRatingWhenSocialRatingsDeprecated(text, rating);
		}
		else
		{
			ULS.SendTraceTag(6137472u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Monitorable, "DeprecateSocialRatings flight is NOT enabled. SetRating for URL using social DB: {0}.", text);
			rating = checked(rating * 20);
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_Add");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = currentUserProfile.RecordId;
			sqlCommand.Parameters.Add("@userID", SqlDbType.UniqueIdentifier).Value = currentUserProfile.ID;
			sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
			sqlCommand.Parameters.Add("@rating", SqlDbType.Int).Value = rating;
			if (title != null)
			{
				title = HttpUtility.UrlDecode(title);
				sqlCommand.Parameters.Add("@title", SqlDbType.NVarChar, 500).Value = title;
			}
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@lastModifiedTime", SqlDbType.DateTime);
			sqlParameter.Direction = ParameterDirection.Output;
			base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
			if (sqlParameter.Value != null && sqlParameter.Value != DBNull.Value)
			{
				result = (DateTime)sqlParameter.Value;
			}
		}
		return result;
	}

	private SocialRatingAverage GetAverageWhenSocialRatingsDeprecated(Uri url)
	{
		string ratingUrl = "";
		SocialRatingAverage sra = new SocialRatingAverage(this, url, 0f, 0L, DateTime.MinValue, long.MinValue);
		try
		{
			ratingUrl = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url).ToString();
			ULS.SendTraceTag(7115138u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Monitorable, "DeprecateSocialRatings flight is enabled. GetAverage for URL: {0}.", ratingUrl);
			if (!SPUtility.ValidateFormDigest())
			{
				throw new SPException("PageSecurityValidationFailed");
			}
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(ratingUrl);
				using SPWeb web = sPSite.OpenWeb();
				SPListItem listItemFromRatingUrl = GetListItemFromRatingUrl(web, ratingUrl);
				if (listItemFromRatingUrl == null)
				{
					ULS.SendTraceTag(7115139u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "SetRating: Could not find list item for URL: {0}.", ratingUrl);
					throw new InvalidOperationException("ListItemNotFound");
				}
				double num = (listItemFromRatingUrl[RatingCountFieldId] as double?) ?? 0.0;
				double num2 = (listItemFromRatingUrl[AverageRatingFieldId] as double?) ?? 0.0;
				DateTime minValue = DateTime.MinValue;
				long averageID = long.MinValue;
				num2 *= 20.0;
				sra = new SocialRatingAverage(this, url, (float)num2, checked((long)num), minValue, averageID);
				ULS.SendTraceTag(7115140u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Monitorable, "DeprecateSocialRatings flight is enabled. GetAverage succeeded in getting the average rating for URL: {0}.", ratingUrl);
			});
			return sra;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7115141u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "DeprecateSocialRatings flight is enabled. GetAverage failed with unexpected exception processing {0}. Exception:{1}.", ratingUrl, ex.ToString());
			throw;
		}
	}

	private void SetRatingWhenSocialRatingsDeprecated(string ratingUrl, int rating)
	{
		ULS.SendTraceTag(6137473u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Monitorable, "DeprecateSocialRatings flight is enabled. SetRating for URL: {0}.", ratingUrl);
		try
		{
			if (!SPUtility.ValidateFormDigest())
			{
				throw new SPException("PageSecurityValidationFailed");
			}
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(ratingUrl);
				using SPWeb web = sPSite.OpenWeb();
				SPListItem listItemFromRatingUrl = GetListItemFromRatingUrl(web, ratingUrl);
				if (listItemFromRatingUrl == null)
				{
					ULS.SendTraceTag(6137474u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "SetRating: Could not find list item for URL: {0}.", ratingUrl);
					throw new InvalidOperationException("ListItemNotFound");
				}
				double num = ((listItemFromRatingUrl[RatingCountFieldId] == null) ? 0.0 : ((double)listItemFromRatingUrl[RatingCountFieldId]));
				double num2 = ((listItemFromRatingUrl[AverageRatingFieldId] == null) ? 0.0 : ((double)listItemFromRatingUrl[AverageRatingFieldId]));
				listItemFromRatingUrl[AverageRatingFieldId] = (num2 * num + (double)rating) / (num + 1.0);
				listItemFromRatingUrl[RatingCountFieldId] = num + 1.0;
				listItemFromRatingUrl.SystemUpdate(incrementListItemVersion: false);
				ULS.SendTraceTag(6137475u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Monitorable, "DeprecateSocialRatings flight is enabled. SetRating succeeded in setting average rating and rating count for URL: {0}.", ratingUrl);
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6137476u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "DeprecateSocialRatings flight is enabled. SetRating failed with unexpected exception processing {0}. Exception:{1}.", ratingUrl, ex.ToString());
			throw;
		}
	}

	/// <summary>Deletes a rating submitted by the current user for the specified URL.</summary>
	/// <param name="url"></param>
	public void DeleteRating(Uri url)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		UserProfile currentUserProfile = GetCurrentUserProfile();
		if (currentUserProfile == null)
		{
			throw new UnauthorizedAccessException();
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_Delete");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = currentUserProfile.RecordId;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	/// <summary>Deletes all ratings submitted by a specified user.</summary>
	/// <param name="user"></param>
	public void DeleteRating(UserProfile user)
	{
		if (user == null)
		{
			throw new ArgumentNullException("user");
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_DeleteForUser");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = user.RecordId;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	/// <summary>Retrieves the average rating, on a scale of 0-5, for the specified URL.</summary>
	/// <param name="url"></param>
	public SocialRatingAverage GetAverage(Uri url)
	{
		SocialRatingAverage item = null;
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		UserProfile currentUserProfile = GetCurrentUserProfile();
		if (currentUserProfile == null)
		{
			throw new UnauthorizedAccessException();
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		string text = url.ToString();
		if (SPContext.Current == null)
		{
			ULS.SendTraceTag(7115142u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "SetRating: SPContext is null while rating item: {0}", text);
			throw new InvalidOperationException();
		}
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DeprecateSocialRatings))
		{
			item = GetAverageWhenSocialRatingsDeprecated(url);
		}
		else
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialRatings_GetAverage");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@ratingAvg", SqlDbType.Float);
			sqlParameter.Direction = ParameterDirection.Output;
			SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@lastModifiedTime", SqlDbType.DateTime);
			sqlParameter2.Direction = ParameterDirection.Output;
			SqlParameter sqlParameter3 = sqlCommand.Parameters.Add("@ratingCount", SqlDbType.BigInt);
			sqlParameter3.Direction = ParameterDirection.Output;
			SqlParameter sqlParameter4 = sqlCommand.Parameters.Add("@averageID", SqlDbType.BigInt);
			sqlParameter4.Direction = ParameterDirection.Output;
			base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
			float avg = float.MinValue;
			if (sqlParameter.Value != null && sqlParameter.Value != DBNull.Value)
			{
				avg = (float)(double)sqlParameter.Value;
			}
			DateTime lmt = DateTime.MinValue;
			if (sqlParameter2.Value != null && sqlParameter2.Value != DBNull.Value)
			{
				lmt = (DateTime)sqlParameter2.Value;
			}
			long count = long.MinValue;
			if (sqlParameter3.Value != null && sqlParameter3.Value != DBNull.Value)
			{
				count = (long)sqlParameter3.Value;
			}
			long averageID = long.MinValue;
			if (sqlParameter4.Value != null && sqlParameter4.Value != DBNull.Value)
			{
				averageID = (long)sqlParameter4.Value;
			}
			url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(url);
			item = new SocialRatingAverage(this, url, avg, count, lmt, averageID);
		}
		return SecurityTrim(item);
	}

	/// <summary>Retrieves the average rating for the specified URL and updates the corresponding list item (represented by the URL) with the average rating and rating count.</summary>
	/// <param name="url"></param>
	public void PropagateRating(Uri url)
	{
		SocialRatingAverage average = GetAverage(url);
		PropagateRating(average);
	}

	private List<SocialRatingAverage> SecurityTrim(List<SocialRatingAverage> socialRatingAverages)
	{
		if (socialRatingAverages == null)
		{
			throw new ArgumentNullException("socialRatingAverages");
		}
		if (base.IsSocialAdmin)
		{
			return socialRatingAverages;
		}
		List<Uri> target = socialRatingAverages.ConvertAll((SocialRatingAverage item) => item.Url);
		List<Uri> list = Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmer.GetTrimmer(base.UserProfileApplicationProxy, base.PartitionID).Trim(target);
		List<SocialRatingAverage> list2 = new List<SocialRatingAverage>();
		foreach (SocialRatingAverage socialRatingAverage in socialRatingAverages)
		{
			if (list.Contains(socialRatingAverage.Url))
			{
				list2.Add(socialRatingAverage);
			}
		}
		return list2;
	}

	private SocialRatingAverage SecurityTrim(SocialRatingAverage item)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		List<SocialRatingAverage> list = new List<SocialRatingAverage>();
		list.Add(item);
		List<SocialRatingAverage> list2 = SecurityTrim(list);
		if (list2.Count == 0)
		{
			return null;
		}
		return item;
	}

	private static SPListItem GetListItemFromRatingUrl(SPWeb web, string ratingUrl)
	{
		SPListItem sPListItem = GetListItemFromFile(web, ratingUrl);
		if (sPListItem == null)
		{
			sPListItem = GetListItemFromUrl(web, ratingUrl);
		}
		if (sPListItem == null)
		{
			sPListItem = GetDocumentSetFromUrl(web, ratingUrl);
		}
		return sPListItem;
	}

	private static SPListItem GetDocumentSetFromUrl(SPWeb web, string ratingUrl)
	{
		SPListItem result = null;
		SPFolder folder = web.GetFolder(ratingUrl);
		if (folder.Exists)
		{
			result = folder.Item;
		}
		return result;
	}

	private static SPListItem GetListItemFromFile(SPWeb web, string strUrl)
	{
		SPListItem result = null;
		SPFile file = web.GetFile(strUrl);
		if (file.Exists)
		{
			result = file.Item;
		}
		return result;
	}

	private static SPListItem GetListItemFromUrl(SPWeb web, string strUrl)
	{
		SPListItem result = null;
		Uri uri = new Uri(strUrl);
		NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(uri.Query);
		string text = nameValueCollection["ID"];
		string text2 = nameValueCollection["LISTID"];
		int result2 = 0;
		SPList sPList = null;
		if (!string.IsNullOrEmpty(text) && int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out result2))
		{
			if (!string.IsNullOrEmpty(text2))
			{
				Guid uniqueID = new Guid(text2);
				sPList = web.Lists[uniqueID];
			}
			else
			{
				sPList = web.GetListFromUrl(strUrl);
			}
		}
		if (sPList != null && result2 > 0)
		{
			result = sPList.GetItemById(result2);
		}
		return result;
	}
}
