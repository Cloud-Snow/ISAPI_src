using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.ContentPush;

namespace Microsoft.Office.Server.Search.Administration;

internal class PushTenantHandler
{
	internal class TenantCacheEntry
	{
		internal Guid PushTenantId;

		internal PushTenantInformation PushTenantInformation;

		internal long Created;

		internal bool Used;
	}

	private class TenantCacheLock
	{
	}

	private const string UpdateTenantScript = "\r\ndeclare @StoredPushTenantId uniqueidentifier\r\ndeclare @StoredIndexPartitionId uniqueidentifier\r\ndeclare @StoredCurrentCertificateThumbprint varchar(60)\r\ndeclare @StoredUrn nvarchar(128)\r\ndeclare @StoredAdOU nvarchar(128)\r\ndeclare @StoredPortalUrl nvarchar(128)\r\n\r\nSELECT @StoredPushTenantId = PushTenantId\r\n      ,@StoredIndexPartitionId = IndexPartitionId\r\n      ,@StoredCurrentCertificateThumbprint = CurrentCertificateThumbprint\r\n      ,@StoredUrn = Urn\r\n      ,@StoredAdOU = AdOU\r\n      ,@StoredPortalUrl = PortalUrl\r\n  FROM dbo.MSSContentPushTenants\r\n  WHERE PushTenantId = @PushTenantId\r\n  \r\nIF @@ROWCOUNT = 0\r\nBEGIN\r\n\tINSERT INTO dbo.MSSContentPushTenants VALUES(\r\n\t\t@PushTenantId,\r\n\t\t@IndexPartitionId,\r\n\t\t@CurrentCertificateThumbprint,\r\n\t\t@Urn,\r\n\t\t@AdOU,\r\n\t\t@PortalUrl\r\n\t)\r\nEND\r\nELSE\r\nBEGIN\r\n\tif @IndexPartitionId IS NOT NULL\r\n\tBEGIN\r\n\t\tset @StoredIndexPartitionId = @IndexPartitionId\r\n\tEND\r\n\t\r\n\tif @CurrentCertificateThumbprint IS NOT NULL\r\n\tBEGIN\r\n\t\tset @StoredCurrentCertificateThumbprint = @CurrentCertificateThumbprint\r\n\tEND\r\n\t\r\n\tif @Urn IS NOT NULL\r\n\tBEGIN\r\n\t\tset @StoredUrn = @Urn\r\n\tEND\r\n\t\r\n\tif @AdOU IS NOT NULL\r\n\tBEGIN\r\n\t\tset @StoredAdOU = @AdOU\r\n\tEND\r\n\t\r\n\tif @PortalUrl IS NOT NULL\r\n\tBEGIN\r\n\t\tset @StoredPortalUrl = @PortalUrl\r\n\tEND\r\n\t\r\n\t\r\n\tUPDATE dbo.MSSContentPushTenants SET\r\n\t\tIndexPartitionId = @StoredIndexPartitionId,\r\n\t\tCurrentCertificateThumbprint = @StoredCurrentCertificateThumbprint,\r\n\t\tUrn = @StoredUrn,\r\n\t\tAdOu = @StoredAdOU,\r\n\t\tPortalUrl = @StoredPortalUrl\r\n\t\tWHERE PushTenantId = @PushTenantId \r\nEND\r\n";

	private const string GetTenantScript = "\r\nIF EXISTS (SELECT * FROM sysobjects WHERE id = object_id(N'dbo.' + N'MSSContentPushTenants')\r\n            AND OBJECTPROPERTY(id, N'IsUserTable') = 1)\r\nBEGIN\r\n  SELECT IndexPartitionId\r\n      ,CurrentCertificateThumbprint\r\n      ,Urn\r\n      ,AdOU\r\n      ,PortalUrl\r\n    FROM dbo.MSSContentPushTenants\r\n    WHERE PushTenantId = @PushTenantId\r\nEND\r\n";

	private readonly Stopwatch stopwatch;

	private readonly TenantCacheEntry[] entries;

	private readonly IDictionary<Guid, int> dictionary;

	private readonly int cacheLifetime;

	private int clockHand;

	private TenantCacheLock mutex = new TenantCacheLock();

	internal PushTenantHandler(int cacheSize, int cacheLifetime)
	{
		stopwatch = new Stopwatch();
		stopwatch.Start();
		entries = new TenantCacheEntry[cacheSize];
		dictionary = new Dictionary<Guid, int>(cacheSize);
		this.cacheLifetime = cacheLifetime;
		clockHand = 0;
	}

	internal TenantCacheEntry Get(Guid pushTenantId)
	{
		lock (mutex)
		{
			long elapsedMilliseconds = stopwatch.ElapsedMilliseconds;
			if (dictionary.TryGetValue(pushTenantId, out var value))
			{
				TenantCacheEntry tenantCacheEntry = entries[value];
				if (elapsedMilliseconds - tenantCacheEntry.Created < cacheLifetime)
				{
					tenantCacheEntry.Used = true;
					return tenantCacheEntry;
				}
				dictionary.Remove(pushTenantId);
				tenantCacheEntry.Used = false;
				tenantCacheEntry.PushTenantInformation = null;
				tenantCacheEntry.PushTenantId = Guid.Empty;
			}
			return null;
		}
	}

	internal TenantCacheEntry Update(Guid pushTenantId, PushTenantInformation pushTenantInformation)
	{
		lock (mutex)
		{
			long elapsedMilliseconds = stopwatch.ElapsedMilliseconds;
			TenantCacheEntry tenantCacheEntry;
			if (dictionary.TryGetValue(pushTenantId, out var value))
			{
				tenantCacheEntry = entries[value];
			}
			else
			{
				tenantCacheEntry = null;
				while (tenantCacheEntry == null)
				{
					TenantCacheEntry tenantCacheEntry2 = entries[clockHand];
					if (tenantCacheEntry2 == null)
					{
						tenantCacheEntry = new TenantCacheEntry();
						dictionary[pushTenantId] = clockHand;
						tenantCacheEntry.PushTenantId = pushTenantId;
						entries[clockHand] = tenantCacheEntry;
					}
					else if (tenantCacheEntry2.Used && elapsedMilliseconds - tenantCacheEntry2.Created < cacheLifetime)
					{
						tenantCacheEntry2.Used = false;
					}
					else
					{
						tenantCacheEntry = tenantCacheEntry2;
						if (tenantCacheEntry2.PushTenantId.Equals(Guid.Empty))
						{
							dictionary.Remove(tenantCacheEntry2.PushTenantId);
						}
						dictionary[pushTenantId] = clockHand;
						tenantCacheEntry.PushTenantId = pushTenantId;
					}
					clockHand++;
					if (clockHand >= entries.Length)
					{
						clockHand = 0;
					}
				}
			}
			tenantCacheEntry.Used = true;
			tenantCacheEntry.Created = elapsedMilliseconds;
			tenantCacheEntry.PushTenantInformation = pushTenantInformation;
			return tenantCacheEntry;
		}
	}

	private static string GetNullableString(SqlDataReader reader, int position)
	{
		if (!reader.IsDBNull(position))
		{
			return reader.GetString(position);
		}
		return null;
	}

	private static SqlParameter SqlNullableGuid(string paramName, Guid value)
	{
		return new SqlParameter(paramName, SqlDbType.UniqueIdentifier, 0, ParameterDirection.Input, isNullable: true, 0, 0, null, DataRowVersion.Current, Guid.Empty.Equals(value) ? DBNull.Value : ((object)value));
	}

	private static SqlParameter SqlNullableVarChar(string paramName, int size, string value)
	{
		return new SqlParameter(paramName, SqlDbType.VarChar, size, ParameterDirection.Input, isNullable: true, 0, 0, null, DataRowVersion.Current, (value == null) ? ((IConvertible)DBNull.Value) : ((IConvertible)value));
	}

	private static SqlParameter SqlNullableNVarChar(string paramName, int size, string value)
	{
		return new SqlParameter(paramName, SqlDbType.NVarChar, size, ParameterDirection.Input, isNullable: true, 0, 0, null, DataRowVersion.Current, (value == null) ? ((IConvertible)DBNull.Value) : ((IConvertible)value));
	}

	public void PreparePushTenant(SearchServiceApplication searchServiceApplication, PushTenantInformation tenantInfo)
	{
		using (SqlCommand sqlCommand = new SqlCommand("\r\ndeclare @StoredPushTenantId uniqueidentifier\r\ndeclare @StoredIndexPartitionId uniqueidentifier\r\ndeclare @StoredCurrentCertificateThumbprint varchar(60)\r\ndeclare @StoredUrn nvarchar(128)\r\ndeclare @StoredAdOU nvarchar(128)\r\ndeclare @StoredPortalUrl nvarchar(128)\r\n\r\nSELECT @StoredPushTenantId = PushTenantId\r\n      ,@StoredIndexPartitionId = IndexPartitionId\r\n      ,@StoredCurrentCertificateThumbprint = CurrentCertificateThumbprint\r\n      ,@StoredUrn = Urn\r\n      ,@StoredAdOU = AdOU\r\n      ,@StoredPortalUrl = PortalUrl\r\n  FROM dbo.MSSContentPushTenants\r\n  WHERE PushTenantId = @PushTenantId\r\n  \r\nIF @@ROWCOUNT = 0\r\nBEGIN\r\n\tINSERT INTO dbo.MSSContentPushTenants VALUES(\r\n\t\t@PushTenantId,\r\n\t\t@IndexPartitionId,\r\n\t\t@CurrentCertificateThumbprint,\r\n\t\t@Urn,\r\n\t\t@AdOU,\r\n\t\t@PortalUrl\r\n\t)\r\nEND\r\nELSE\r\nBEGIN\r\n\tif @IndexPartitionId IS NOT NULL\r\n\tBEGIN\r\n\t\tset @StoredIndexPartitionId = @IndexPartitionId\r\n\tEND\r\n\t\r\n\tif @CurrentCertificateThumbprint IS NOT NULL\r\n\tBEGIN\r\n\t\tset @StoredCurrentCertificateThumbprint = @CurrentCertificateThumbprint\r\n\tEND\r\n\t\r\n\tif @Urn IS NOT NULL\r\n\tBEGIN\r\n\t\tset @StoredUrn = @Urn\r\n\tEND\r\n\t\r\n\tif @AdOU IS NOT NULL\r\n\tBEGIN\r\n\t\tset @StoredAdOU = @AdOU\r\n\tEND\r\n\t\r\n\tif @PortalUrl IS NOT NULL\r\n\tBEGIN\r\n\t\tset @StoredPortalUrl = @PortalUrl\r\n\tEND\r\n\t\r\n\t\r\n\tUPDATE dbo.MSSContentPushTenants SET\r\n\t\tIndexPartitionId = @StoredIndexPartitionId,\r\n\t\tCurrentCertificateThumbprint = @StoredCurrentCertificateThumbprint,\r\n\t\tUrn = @StoredUrn,\r\n\t\tAdOu = @StoredAdOU,\r\n\t\tPortalUrl = @StoredPortalUrl\r\n\t\tWHERE PushTenantId = @PushTenantId \r\nEND\r\n"))
		{
			sqlCommand.CommandType = CommandType.Text;
			sqlCommand.Parameters.AddWithValue("@PushTenantId", tenantInfo.PushTenantId);
			sqlCommand.Parameters.Add(SqlNullableGuid("@IndexPartitionId", tenantInfo.IndexPartitionId));
			sqlCommand.Parameters.Add(SqlNullableVarChar("@CurrentCertificateThumbprint", 60, tenantInfo.CurrentCertificateThumbprint));
			sqlCommand.Parameters.Add(SqlNullableNVarChar("@Urn", 128, tenantInfo.Urn));
			sqlCommand.Parameters.Add(SqlNullableNVarChar("@AdOU", 128, tenantInfo.AdOU));
			sqlCommand.Parameters.Add(SqlNullableNVarChar("@PortalUrl", 128, tenantInfo.PortalUrl));
			searchServiceApplication.SearchSettingsStoreSqlSession.ExecuteNonQuery(sqlCommand);
		}
		if (tenantInfo.IndexPartitionId != tenantInfo.PushTenantId)
		{
			using (SqlCommand sqlCommand2 = new SqlCommand("\r\ndeclare @StoredPushTenantId uniqueidentifier\r\ndeclare @StoredIndexPartitionId uniqueidentifier\r\ndeclare @StoredCurrentCertificateThumbprint varchar(60)\r\ndeclare @StoredUrn nvarchar(128)\r\ndeclare @StoredAdOU nvarchar(128)\r\ndeclare @StoredPortalUrl nvarchar(128)\r\n\r\nSELECT @StoredPushTenantId = PushTenantId\r\n      ,@StoredIndexPartitionId = IndexPartitionId\r\n      ,@StoredCurrentCertificateThumbprint = CurrentCertificateThumbprint\r\n      ,@StoredUrn = Urn\r\n      ,@StoredAdOU = AdOU\r\n      ,@StoredPortalUrl = PortalUrl\r\n  FROM dbo.MSSContentPushTenants\r\n  WHERE PushTenantId = @PushTenantId\r\n  \r\nIF @@ROWCOUNT = 0\r\nBEGIN\r\n\tINSERT INTO dbo.MSSContentPushTenants VALUES(\r\n\t\t@PushTenantId,\r\n\t\t@IndexPartitionId,\r\n\t\t@CurrentCertificateThumbprint,\r\n\t\t@Urn,\r\n\t\t@AdOU,\r\n\t\t@PortalUrl\r\n\t)\r\nEND\r\nELSE\r\nBEGIN\r\n\tif @IndexPartitionId IS NOT NULL\r\n\tBEGIN\r\n\t\tset @StoredIndexPartitionId = @IndexPartitionId\r\n\tEND\r\n\t\r\n\tif @CurrentCertificateThumbprint IS NOT NULL\r\n\tBEGIN\r\n\t\tset @StoredCurrentCertificateThumbprint = @CurrentCertificateThumbprint\r\n\tEND\r\n\t\r\n\tif @Urn IS NOT NULL\r\n\tBEGIN\r\n\t\tset @StoredUrn = @Urn\r\n\tEND\r\n\t\r\n\tif @AdOU IS NOT NULL\r\n\tBEGIN\r\n\t\tset @StoredAdOU = @AdOU\r\n\tEND\r\n\t\r\n\tif @PortalUrl IS NOT NULL\r\n\tBEGIN\r\n\t\tset @StoredPortalUrl = @PortalUrl\r\n\tEND\r\n\t\r\n\t\r\n\tUPDATE dbo.MSSContentPushTenants SET\r\n\t\tIndexPartitionId = @StoredIndexPartitionId,\r\n\t\tCurrentCertificateThumbprint = @StoredCurrentCertificateThumbprint,\r\n\t\tUrn = @StoredUrn,\r\n\t\tAdOu = @StoredAdOU,\r\n\t\tPortalUrl = @StoredPortalUrl\r\n\t\tWHERE PushTenantId = @PushTenantId \r\nEND\r\n"))
			{
				sqlCommand2.CommandType = CommandType.Text;
				sqlCommand2.Parameters.AddWithValue("@PushTenantId", tenantInfo.IndexPartitionId);
				sqlCommand2.Parameters.Add(SqlNullableGuid("@IndexPartitionId", tenantInfo.IndexPartitionId));
				sqlCommand2.Parameters.Add(SqlNullableVarChar("@CurrentCertificateThumbprint", 60, tenantInfo.CurrentCertificateThumbprint));
				sqlCommand2.Parameters.Add(SqlNullableNVarChar("@Urn", 128, tenantInfo.Urn));
				sqlCommand2.Parameters.Add(SqlNullableNVarChar("@AdOU", 128, tenantInfo.AdOU));
				sqlCommand2.Parameters.Add(SqlNullableNVarChar("@PortalUrl", 128, tenantInfo.PortalUrl));
				searchServiceApplication.SearchSettingsStoreSqlSession.ExecuteNonQuery(sqlCommand2);
			}
			SearchContentServiceBackendClient.Get(searchServiceApplication).AddTenantIdMapping(tenantInfo.PushTenantId.ToString(), tenantInfo.IndexPartitionId.ToString());
		}
	}

	public PushTenantInformation GetPushTenantInfo(SearchServiceApplication searchServiceApplication, Guid pushTenantId)
	{
		TenantCacheEntry tenantCacheEntry = Get(pushTenantId);
		if (tenantCacheEntry != null)
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx))
			{
				if (tenantCacheEntry.PushTenantInformation == null)
				{
					ULS.SendTraceTag(6631639u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, "Push tenant mapping for {0} from cache: not mapped", pushTenantId);
				}
				else
				{
					ULS.SendTraceTag(6631640u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, "Push tenant mapping for {0} from cache: {1} ", pushTenantId, tenantCacheEntry.PushTenantInformation.IndexPartitionId);
				}
			}
			return tenantCacheEntry.PushTenantInformation;
		}
		PushTenantInformation pushTenantInformation = null;
		using (SqlCommand sqlCommand = new SqlCommand("\r\nIF EXISTS (SELECT * FROM sysobjects WHERE id = object_id(N'dbo.' + N'MSSContentPushTenants')\r\n            AND OBJECTPROPERTY(id, N'IsUserTable') = 1)\r\nBEGIN\r\n  SELECT IndexPartitionId\r\n      ,CurrentCertificateThumbprint\r\n      ,Urn\r\n      ,AdOU\r\n      ,PortalUrl\r\n    FROM dbo.MSSContentPushTenants\r\n    WHERE PushTenantId = @PushTenantId\r\nEND\r\n"))
		{
			sqlCommand.CommandType = CommandType.Text;
			sqlCommand.Parameters.AddWithValue("@PushTenantId", pushTenantId);
			using SqlDataReader sqlDataReader = searchServiceApplication.SearchSettingsStoreSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.Read())
			{
				PushTenantInformation pushTenantInformation2 = new PushTenantInformation();
				pushTenantInformation2.PushTenantId = pushTenantId;
				pushTenantInformation2.IndexPartitionId = (sqlDataReader.IsDBNull(0) ? Guid.Empty : sqlDataReader.GetGuid(0));
				pushTenantInformation2.CurrentCertificateThumbprint = GetNullableString(sqlDataReader, 1);
				pushTenantInformation2.Urn = GetNullableString(sqlDataReader, 2);
				pushTenantInformation2.AdOU = GetNullableString(sqlDataReader, 3);
				pushTenantInformation2.PortalUrl = GetNullableString(sqlDataReader, 4);
				pushTenantInformation = pushTenantInformation2;
			}
		}
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose))
		{
			if (pushTenantInformation == null)
			{
				ULS.SendTraceTag(6631641u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Push tenant mapping for {0} not found in database", pushTenantId);
			}
			else
			{
				ULS.SendTraceTag(6631642u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Push tenant mapping for {0} from database: {1} ", pushTenantId, pushTenantInformation.IndexPartitionId);
			}
		}
		Update(pushTenantId, pushTenantInformation);
		return pushTenantInformation;
	}
}
