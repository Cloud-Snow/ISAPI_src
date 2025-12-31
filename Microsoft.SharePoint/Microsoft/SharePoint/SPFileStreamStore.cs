using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Linq;
using AbsBlobStore;
using Cobalt;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.CoordinatedStreamBuffer;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Win32;

namespace Microsoft.SharePoint;

internal class SPFileStreamStore
{
	internal const long BSN_UNASSIGNED = 11L;

	internal const long STREAMID_UNASSIGNED = 10L;

	internal const long V_NEXTBSN_INITIALVALUE = 100L;

	internal const byte CONTENT_PARTITION = 0;

	internal const byte METADATA_PARTITION = 1;

	internal const byte EDITORSTABLE_PARTITION = 2;

	internal const byte REFCOUNTBLOB_PARTITION = 3;

	internal const byte WAC_CONVERTED_DOCUMENT = 4;

	internal const byte WAC_UPDATES_PARTITION = 5;

	internal const byte VERSIONINGBLOB_PARTITION = 6;

	internal const byte BITS_PARTITION = 7;

	internal const byte PREVIEW_PARTITION = 249;

	internal const byte CONTENTALLOC_PARTITION = 251;

	internal const byte TELEMETRY_PARTITION = 254;

	internal const byte MRT_PARTITION = byte.MaxValue;

	internal const string MRT_PARTITION_ID = "74589eb4-8ff2-495F-8977-7b60aa1c50d2";

	internal const string PREVIEW_PARTITION_ID = "74508fd7-9820-49b3-9c40-d4047c957104";

	internal const string BITS_PARTITION_ID = "e6b00f77-89a8-408b-945e-fbced4666893";

	internal const string CONTENTALLOC_PARTITION_ID = "39a3cbc1-a262-4d44-97e7-6331b8814b43";

	internal static HashSet<string> PartitionsToNukeOnSave = new HashSet<string>(new string[3] { "74508fd7-9820-49b3-9c40-d4047c957104", "e6b00f77-89a8-408b-945e-fbced4666893", "74589eb4-8ff2-495F-8977-7b60aa1c50d2" });

	internal static Dictionary<string, byte> PartitionMapping = new Dictionary<string, byte>
	{
		{ "00000000-0000-0000-0000-000000000000", 0 },
		{ "383adc0b-e66e-4438-95e6-e39ef9720122", 1 },
		{ "7808f4dd-2385-49d6-b7ce-37aca5e43602", 2 },
		{ "2a965d98-08e7-41f2-ab64-9f17c2c3c497", 3 },
		{ "4ec1ef13-0b47-4707-9376-3f0f10d0228d", 4 },
		{ "bbd4e3c0-21b4-463d-9279-9c5a9406aa8f", 5 },
		{ "134ab3f4-cdcb-4260-925a-0d02e3d25c88", 6 },
		{ "e6b00f77-89a8-408b-945e-fbced4666893", 7 },
		{ "74508fd7-9820-49b3-9c40-d4047c957104", 249 },
		{ "ba5122ac-1ba0-4515-b29c-8d1909f0650f", 254 },
		{
			"74589eb4-8ff2-495F-8977-7b60aa1c50d2",
			byte.MaxValue
		},
		{ "39a3cbc1-a262-4d44-97e7-6331b8814b43", 251 }
	};

	private bool m_initedFromNativeCode;

	private ISPFileStreamStoreDataSource m_dataSource;

	internal long ContentAllocBsn
	{
		get
		{
			if (Partition != 0)
			{
				if (Partition == 251)
				{
					throw new InvalidOperationException("Cannot get content alloc bsn on non-content partition store");
				}
				return CurrentStoreBSN;
			}
			return m_dataSource.ContentAllocBsn;
		}
	}

	public bool FilePropertiesAndSqlAvailable
	{
		get
		{
			if (SqlSession != null)
			{
				return Level != (SPFileLevel)0;
			}
			return false;
		}
	}

	public long OldStreamLength
	{
		get
		{
			if (Partition != 0)
			{
				return 0L;
			}
			return m_dataSource.OldStreamLength;
		}
	}

	public string ServerRelativeUrl => m_dataSource.ServerRelativeUrl;

	public SPBasePermissions EffectivePermMask => m_dataSource.EffectivePermMask;

	public int? UserId => m_dataSource.UserId;

	public string UserName => m_dataSource.UserName;

	internal SPRbsCollectionId RbsCollectionId => m_dataSource.RbsCollectionId;

	internal bool UseNewMRTStore
	{
		get
		{
			SPFarm local = SPFarm.Local;
			if (local != null)
			{
				SPContentDatabase sPContentDatabase = (SPContentDatabase)local.GetObject(DatabaseId);
				if (sPContentDatabase != null && sPContentDatabase.SupportsNextBSNAllocated && !local.ServerDebugFlags.Contains(25021))
				{
					return Partition == 0;
				}
				return false;
			}
			return true;
		}
	}

	public Guid DatabaseId => m_dataSource.DatabaseId;

	public Guid SiteId => m_dataSource.SiteId;

	public Guid DocId => m_dataSource.DocId;

	public Guid ParentId => m_dataSource.ParentId;

	public bool IsContentAllocStore => Partition == 251;

	public byte Partition { get; private set; }

	public int HistVersion => m_dataSource.HistVersion;

	public SPFileLevel Level => m_dataSource.Level;

	public int? ContentVersion => m_dataSource.ContentVersion;

	public bool FileExists => m_dataSource.FileExists;

	public long CurrentStoreBSN => m_dataSource.GetCurrentStoreBSN(Partition);

	public HostBlobStoreSchema SourceHostBlobStoreSchema => m_dataSource.StreamSchema.GetHostBlobStoreSchema();

	public CobaltFilePartition.Schema SourceFileSchema => m_dataSource.StreamSchema.GetCobaltFileSchema();

	public bool SourceCellSchemaIsGenericFda
	{
		get
		{
			if (SourceCellSchemaIsGenericFdaOverride.HasValue)
			{
				return SourceCellSchemaIsGenericFdaOverride.Value;
			}
			return m_dataSource.StreamSchema.GetCellSchemaIsGenericFda();
		}
	}

	internal SPFileStreamSchema SourceCellSchema => m_dataSource.StreamSchema.GetCellSchema();

	internal bool? SourceCellSchemaIsGenericFdaOverride { get; set; }

	internal SqlSession SqlSession => m_dataSource.SqlSession;

	public CobaltFilePartition.Schema TargetFileSchema => IntegrationUtils.GetTargetFileSchema();

	public int TargetBlobSize => IntegrationUtils.GetTargetBlobSize();

	internal bool InitedFromNativeCode => m_initedFromNativeCode;

	internal static DateTime? GetUTCExpirationDateForPartition(byte partition)
	{
		switch (partition)
		{
		case 251:
		case byte.MaxValue:
			return DateTime.UtcNow + new TimeSpan(4, 0, 0);
		case 254:
			return DateTime.UtcNow + new TimeSpan(14, 0, 0, 0);
		case 4:
		case 5:
			return DateTime.UtcNow + new TimeSpan(7, 0, 0, 0);
		case 7:
			return DateTime.UtcNow + new TimeSpan(1, 0, 0, 0);
		case 249:
			return DateTime.UtcNow + new TimeSpan(30, 0, 0, 0);
		default:
			return null;
		}
	}

	internal static bool IsContentPartition(byte partition)
	{
		return partition == 0;
	}

	internal SPFileStreamStore(bool initedFromNativeCode, Guid databaseId)
	{
		m_dataSource = new SPFileStreamStoreDataSource(databaseId);
		m_initedFromNativeCode = initedFromNativeCode;
	}

	internal SPFileStreamStore(ref SPFileInfo fileInfo, byte partition, SqlSession session, bool initedFromNativeCode)
		: this(fileInfo.databaseId, fileInfo.siteId, fileInfo.parentId, fileInfo.docId, fileInfo.serverRelUrl, fileInfo.oldStreamLen, partition, fileInfo.histVersion, (SPFileLevel)fileInfo.level, (fileInfo.contentVer == -1) ? ((int?)null) : new int?(fileInfo.contentVer), fileInfo.fileExists != 0, fileInfo.nextBSN, fileInfo.nextBSNAllocated, (SPFileStreamSchema)fileInfo.streamSchema, new SPRbsCollectionId(fileInfo.rbsCollectionId), (fileInfo.userId == -1) ? ((int?)null) : new int?(fileInfo.userId), SPBasePermissions.FullMask, session, initedFromNativeCode)
	{
	}

	internal SPFileStreamStore(Guid databaseId, Guid siteId, Guid parentId, Guid docId, string servRelUrl, long oldStreamLen, byte partition, int histVersion, SPFileLevel level, int? contentVersion, bool fileExists, long nextBSNContent, long nextBSNContentAlloc, SPFileStreamSchema sourceSchema, SPRbsCollectionId rbsCollId, int? userId, SPBasePermissions perms, SqlSession session, bool initedFromNativeCode)
	{
		if (nextBSNContent < 100)
		{
			string message = string.Format(CultureInfo.InvariantCulture, "Creating a SPFileStreamStore with a nextBsn of {0}", new object[1] { nextBSNContent });
			throw IntegrationUtils.CreateAndLogCriticalErrorException(ErrorValue.UnspecifiedHostImplementationError, message);
		}
		if (partition != 0 && partition != 251)
		{
			throw new InvalidOperationException("SPFileStreamStore ctor() without SPFile should only be used for content or content alloc");
		}
		byte[] acceptablePartitions = new byte[2] { 0, 251 };
		m_dataSource = new SPFileStreamStoreDataSource(databaseId, siteId, parentId, docId, servRelUrl, oldStreamLen, histVersion, level, contentVersion, fileExists, nextBSNContent, nextBSNContentAlloc, -1L, sourceSchema, rbsCollId, userId, perms, session, acceptablePartitions);
		Partition = partition;
		m_initedFromNativeCode = initedFromNativeCode;
	}

	internal SPFileStreamStore(byte partition, ISPFileStreamStoreDataSource storeDataSource, bool initedFromNativeCode)
	{
		if (storeDataSource == null)
		{
			SPUtility.ThrowArgumentExceptionWithTraceTag(7120216u, ULSCat.msoulscat_WSS_Files, "storeHost", typeof(ArgumentNullException));
		}
		if (!storeDataSource.DoesSupportPartition(partition))
		{
			SPUtility.ThrowArgumentExceptionWithTraceTag(7120217u, ULSCat.msoulscat_WSS_Files, "storeHost", typeof(ArgumentNullException));
		}
		long currentStoreBSN = storeDataSource.GetCurrentStoreBSN(partition);
		if (currentStoreBSN < 100)
		{
			string message = string.Format(CultureInfo.InvariantCulture, "Creating a SPFileStreamStore with a next store BSN of {0} for partitiion {1}", new object[2] { currentStoreBSN, partition });
			throw IntegrationUtils.CreateAndLogCriticalErrorException(ErrorValue.UnspecifiedHostImplementationError, message);
		}
		m_dataSource = storeDataSource;
		m_initedFromNativeCode = initedFromNativeCode;
		Partition = partition;
	}

	internal SPFileStreamStore CreateForContentAlloc()
	{
		if (Partition != 0)
		{
			throw new InvalidOperationException("Cannot create ContentAlloc store on non-content partition store");
		}
		return m_dataSource.CreateFileStreamStoreForContentAlloc(m_initedFromNativeCode);
	}

	internal void Log(string caller)
	{
		if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(1120223u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "SPFileStream at {9}: [Url={7}] [StreamSize={8}] [DocId={0}] [Partition={1}] [HistVer={2}] [Level={3}] [ContentVer={4}] [NextBSN={5}] [SourceSchema={6}]", DocId, Partition, HistVersion, Level, ContentVersion, CurrentStoreBSN, SourceFileSchema, ServerRelativeUrl, OldStreamLength, caller);
		}
	}

	internal static bool ShouldUseNewMRTStore(SPFile file)
	{
		if (!SPFarm.CheckFlag(ServerDebugFlags.DisableNewMRTStore))
		{
			return file.Web.Site.ContentDatabase.SupportsNextBSNAllocated;
		}
		return false;
	}

	internal long GetRestoredTimeTicks()
	{
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			return DateTime.MinValue.Ticks;
		}
		return ((SPContentDatabase)local.GetObject(DatabaseId)).LastModifiedTimeForSync.Ticks;
	}

	public void UpdateProperties(long newCurrentStoreBSN)
	{
		m_dataSource.UpdateBSN(newCurrentStoreBSN, Partition);
	}

	internal SPFileStreamType ConvertBlobTagToSPFileStreamType(BlobTag blobTag)
	{
		return IntegrationUtils.ConvertBlobTagToSPFileStreamType(blobTag, SourceHostBlobStoreSchema);
	}

	internal BlobTag ConvertSPFileStreamTypeToBlobTag(SPFileStreamType byteTag)
	{
		return IntegrationUtils.ConvertSPFileStreamTypeToBlobTag(byteTag, SourceHostBlobStoreSchema);
	}

	internal static SPException GetSPExceptionFromSqlException(SqlSession session, SqlException se)
	{
		Exception ex = null;
		if (SqlSession.ShouldRetryForException(session?.IsSqlAzure ?? false, se))
		{
			ex = new SPException(SPResource.GetString("SaveConflict"), (int)SPWin32ErrorHelper.HresultFromWin32(1150u));
		}
		else
		{
			int number = se.Number;
			ex = ((number != 1205 && number != 2601 && number != 2627) ? new SPException(SPResource.GetString("GenericUnexpectedError")) : new SPException(SPResource.GetString("SaveConflict"), (int)SPWin32ErrorHelper.HresultFromWin32(1150u)));
		}
		ULS.SendTraceTag(4023749u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "Translated SqlException [{0}] --> [{1}]", se, ex);
		throw ex;
	}

	private static int GetMaxMillisecondsDuration(IEnumerable<AbsBlobInfo> blobInfos)
	{
		long num = blobInfos.Sum((AbsBlobInfo blobInfo) => Math.Max(blobInfo.Data.Length >> 20, 1L) * 400);
		return Math.Max((int)num, 2000);
	}

	private static bool IsDirectWriteToAzureEnabledForPartition(byte partition)
	{
		if (partition != 1 && partition != 2 && partition != 3)
		{
			return partition != 6;
		}
		return false;
	}

	internal static bool IsDirectWriteToAzureEnabled(SPFarm farm, Guid databaseId, long? fileLength, byte partition)
	{
		if (fileLength.HasValue && fileLength.Value < 0)
		{
			return false;
		}
		if (farm == null)
		{
			return false;
		}
		if (farm.ServerDebugFlags.Contains(6000))
		{
			return false;
		}
		if (!IsDirectWriteToAzureEnabledForPartition(partition))
		{
			return false;
		}
		bool flag = IsContentPartition(partition);
		if (!flag && farm.ServerDebugFlags.Contains(6003))
		{
			return false;
		}
		SPContentDatabase sPContentDatabase = (SPContentDatabase)farm.GetObject(databaseId);
		if (sPContentDatabase == null)
		{
			return false;
		}
		if (flag)
		{
			if (!sPContentDatabase.SupportsDirectWriteToAzure)
			{
				return false;
			}
			if (!sPContentDatabase.EnableDirectWriteToAbs)
			{
				return false;
			}
			return true;
		}
		if (!sPContentDatabase.SupportsNonContentDirectWriteToAzure)
		{
			return false;
		}
		if (!sPContentDatabase.EnableNonContentDirectWriteToAbs)
		{
			return false;
		}
		return true;
	}

	internal static void WriteToAzure(Guid siteId, IList<AbsBlobInfo> writeBlobInfos)
	{
		AbsBlobStoreInfo currentContentAbsStore = AbsHostServices.GetCurrentContentAbsStore();
		if (currentContentAbsStore == null)
		{
			return;
		}
		Guid guid = ULS.CorrelationGetVisibleID();
		RequestConditions requestConditions = new RequestConditions(GetMaxMillisecondsDuration(writeBlobInfos), enableAutoBackoff: false, enableWriteVerification: true, getReadBlobInfoOnly: false, DeleteVerificationLevel.Full, SPFarm.CheckFlag(ServerDebugFlags.DisableCapacityWeightedWrites));
		RequestInfo requestInfo = new RequestInfo(requestConditions, guid);
		using (AbsHostServices.CreateAbsMetricsProvider(guid, siteId.ToString()))
		{
			currentContentAbsStore.WriteBlobs(siteId.ToString(), writeBlobInfos, requestInfo);
		}
	}

	private SPSqlCommand GetPutStreamsCommand(bool allowInterleavedPuts, long bsnBump, List<long> blobIdsToRemoveFromFile, long maxSizePerPartition, bool bSupportsNonContentDirectWrite, out SPStoredProceduresContent.tvpBSNMetadata2 tvpNewBsnData, out object tvpStreamData, out SPStoredProceduresContent.tvpBSNMetadata tvpBsnsAdd, out SPStoredProceduresContent.tvpBSNMetadata tvpBlobIdsDel)
	{
		SPStoredProceduresContent.tvpStreamData newStreamData = null;
		SPStoredProceduresContent.tvpStreamData2 newStreamData2 = null;
		SPSqlCommand result = (bSupportsNonContentDirectWrite ? SPStoredProceduresContent.proc_PutStreamsEx(SiteId, ParentId, DocId, HistVersion, (byte)Level, allowInterleavedPuts ? ((int?)null) : ContentVersion, Partition, allowInterleavedPuts ? ((long?)null) : new long?(CurrentStoreBSN), bsnBump, UserId, out tvpNewBsnData, out newStreamData2, out tvpBsnsAdd, out tvpBlobIdsDel, blobIdsToRemoveFromFile == null, maxSizePerPartition) : SPStoredProceduresContent.proc_PutStreams(SiteId, ParentId, DocId, HistVersion, (byte)Level, allowInterleavedPuts ? ((int?)null) : ContentVersion, Partition, allowInterleavedPuts ? ((long?)null) : new long?(CurrentStoreBSN), bsnBump, UserId, out tvpNewBsnData, out newStreamData, out tvpBsnsAdd, out tvpBlobIdsDel, blobIdsToRemoveFromFile == null, maxSizePerPartition));
		tvpStreamData = ((object)newStreamData2) ?? ((object)newStreamData);
		return result;
	}

	private void UpdateStreamTVP<T>(long? bsn, byte[] data, int? offset, long? length, byte[] rbsId, Guid? absId, byte[] absInfo, T streamData)
	{
		if (!(streamData is SPStoredProceduresContent.tvpStreamData) && !(streamData is SPStoredProceduresContent.tvpStreamData2))
		{
			throw new InvalidOperationException($"streamData is of wrong type: {streamData.GetType()}");
		}
		if ((absId.HasValue && absInfo == null) || (!absId.HasValue && absInfo != null))
		{
			throw new ArgumentException($"Exactly one of absId / absInfo is null. absId: {!absId.HasValue} absInfo: {absInfo == null}");
		}
		if (data == null && !absId.HasValue && rbsId == null)
		{
			throw new ArgumentException("All content / absId / rbsId are null.");
		}
		if (streamData is SPStoredProceduresContent.tvpStreamData2)
		{
			(streamData as SPStoredProceduresContent.tvpStreamData2).Add(bsn, data, offset, length, rbsId, absId, absInfo);
		}
		else
		{
			(streamData as SPStoredProceduresContent.tvpStreamData).Add(bsn, data, offset, length, rbsId);
		}
	}

	public List<HostBlobStore.Blob> GetBlobsById(List<long> streamIds, bool doConsistencyCheck, DisposalEscrow dispEsc = null)
	{
		List<HostBlobStore.Blob> list = null;
		using (new SPMonitoredScope("SPFileStreamStore.GetBlobsById", TraceSeverity.Medium, new SPRequestUsageCounter(0), new SPSqlQueryCounter(0), new SPMemoryCounter(SPCoordinatedStreamBufferFactory.LargestMemoryBufferedFile), new SPCPUCycleCounter(), new SPExecutionTimeCounter(500u)))
		{
			try
			{
				if (!FilePropertiesAndSqlAvailable)
				{
					throw new InvalidOperationException();
				}
				list = new List<HostBlobStore.Blob>();
				SPWebService contentService = SPWebService.ContentService;
				int value = ((contentService == null) ? 64320 : contentService.FileReadChunkSize);
				List<SPCoordinatedStreamBuffer> list2 = new List<SPCoordinatedStreamBuffer>();
				SPSqlCommand sPSqlCommand = null;
				try
				{
					if (streamIds.Count == 1)
					{
						sPSqlCommand = SPStoredProceduresContent.proc_GetStreamById(SiteId, ParentId, DocId, Partition, HistVersion, (byte)Level, doConsistencyCheck ? ContentVersion : ((int?)null), doConsistencyCheck ? new long?(CurrentStoreBSN) : ((long?)null), streamIds[0], value);
					}
					else
					{
						sPSqlCommand = SPStoredProceduresContent.proc_GetStreamsById(SiteId, ParentId, DocId, Partition, HistVersion, (byte)Level, doConsistencyCheck ? ContentVersion : ((int?)null), doConsistencyCheck ? new long?(CurrentStoreBSN) : ((long?)null), out var StreamIds, value);
						foreach (long streamId in streamIds)
						{
							StreamIds.Add(streamId);
						}
					}
					using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.ReadOnlyOpenPermissionCheck, new SPNoCheckSecurableObject()))
					{
						using SqlDataReader sqlDataReader = SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.SequentialAccess);
						while (sqlDataReader.Read())
						{
							SPDocumentStreamResult stmResult;
							SPCoordinatedStreamBuffer sPCoordinatedStreamBuffer = SPCoordinatedStreamBufferFactory.CreateFromStreamRowset(SqlSession, sqlDataReader, startFilling: true, out stmResult);
							list2.Add(sPCoordinatedStreamBuffer);
							HostBlobStore.Blob blob = new HostBlobStore.Blob((ulong)stmResult.streamId, (ulong)stmResult.bsn, new DisposableAtomFromStream(sPCoordinatedStreamBuffer.GetStream()), BlobChangeFrequency.Unknown, ConvertSPFileStreamTypeToBlobTag((SPFileStreamType)stmResult.type), (Partition == 251) ? BlobCommitType.MultiSessionUpdateBlob : BlobCommitType.CommittedBlob);
							list.Add(blob);
							dispEsc?.Add(blob);
						}
					}
					if (sPSqlCommand.ReturnValue != 0)
					{
						throw SPException.FromWin32(sPSqlCommand.ReturnValue);
					}
				}
				catch (SqlException se)
				{
					throw GetSPExceptionFromSqlException(SqlSession, se);
				}
				finally
				{
					sPSqlCommand?.Dispose();
				}
				if (!m_initedFromNativeCode)
				{
					try
					{
						using (new SPMonitoredScope("SPFileStreamStore.GetBlobsById(Wait for stream to fill)", TraceSeverity.Medium, new SPRequestUsageCounter(0), new SPSqlQueryCounter(0), new SPMemoryCounter(SPCoordinatedStreamBufferFactory.LargestMemoryBufferedFile), new SPCPUCycleCounter(), new SPExecutionTimeCounter(500u)))
						{
							foreach (SPCoordinatedStreamBuffer item in list2)
							{
								item.WaitForFullFile();
							}
						}
					}
					catch (Exception innerException)
					{
						throw new ErrorException(new Error(ErrorValue.StoreBusyRetryLater, "Blob fetch failed in GetBlobsById."), innerException);
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(5251163u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "Exception : {0}", ex.ToString());
				ULS.PerfmonIncrement(PCID.GetBlobsByIdFail, 1L);
				throw;
			}
			ULS.PerfmonIncrement(PCID.GetBlobsByIdSuccess, 1L);
			return list;
		}
	}

	public List<HostBlobStore.Blob> GetBlobsAfterBSN(long bsnAfter, SPFileStreamType? typeFilter, bool doConsistencyCheck, out bool moreBlobs, bool allowExpiredBlobs = true, ulong? quotaInBytes = null, SPFileStreamType? typeLEQFilter = null, SPFileStreamType? typeGEQFilter = null, DisposalEscrow dispEsc = null)
	{
		List<HostBlobStore.Blob> list = null;
		using (new SPMonitoredScope("SPFileStreamStore.GetBlobsAfterBsn", TraceSeverity.Medium, new SPRequestUsageCounter(0), new SPSqlQueryCounter(0), new SPMemoryCounter(SPCoordinatedStreamBufferFactory.LargestMemoryBufferedFile), new SPCPUCycleCounter(), new SPExecutionTimeCounter(500u)))
		{
			try
			{
				if (!FilePropertiesAndSqlAvailable)
				{
					throw new InvalidOperationException();
				}
				if ((!typeLEQFilter.HasValue && typeGEQFilter.HasValue) || (typeLEQFilter.HasValue && !typeGEQFilter.HasValue))
				{
					throw SPUtility.GetStandardArgumentException("typeLEQFilter");
				}
				moreBlobs = true;
				list = new List<HostBlobStore.Blob>();
				SPWebService contentService = SPWebService.ContentService;
				int value = ((contentService == null) ? 64320 : contentService.FileReadChunkSize);
				List<SPCoordinatedStreamBuffer> list2 = new List<SPCoordinatedStreamBuffer>();
				long? num;
				if (!quotaInBytes.HasValue)
				{
					num = null;
				}
				else
				{
					SPFarm local = SPFarm.Local;
					if (local != null)
					{
						SPContentDatabase sPContentDatabase = (SPContentDatabase)local.GetObject(DatabaseId);
						SPWebApplication webApplication = sPContentDatabase.WebApplication;
						quotaInBytes = Math.Min(quotaInBytes.Value, webApplication.GetMaxFileSizeForExtensionInBytes(SPUtility.GetUrlLeafExtension(ServerRelativeUrl)));
						num = (long)(1 + quotaInBytes.Value / (ulong)TargetBlobSize);
					}
					else
					{
						num = null;
						quotaInBytes = null;
					}
				}
				ulong num2 = 0uL;
				try
				{
					using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetStreamsAfterBSN(SiteId, ParentId, DocId, Partition, HistVersion, (byte)Level, doConsistencyCheck ? ContentVersion : ((int?)null), doConsistencyCheck ? new long?(CurrentStoreBSN) : ((long?)null), bsnAfter, (byte?)typeFilter, (byte?)typeGEQFilter, (byte?)typeLEQFilter, allowExpiredBlobs, value, num);
					using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.ReadOnlyOpenPermissionCheck, new SPNoCheckSecurableObject()))
					{
						using SqlDataReader sqlDataReader = SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.SequentialAccess);
						while (sqlDataReader.Read())
						{
							SPDocumentStreamResult stmResult;
							SPCoordinatedStreamBuffer sPCoordinatedStreamBuffer = SPCoordinatedStreamBufferFactory.CreateFromStreamRowset(SqlSession, sqlDataReader, startFilling: true, out stmResult);
							num2 += (ulong)stmResult.cbContent;
							if (list.Count > 0 && quotaInBytes.HasValue && quotaInBytes < num2)
							{
								using (sPCoordinatedStreamBuffer.GetStream())
								{
								}
								break;
							}
							list2.Add(sPCoordinatedStreamBuffer);
							HostBlobStore.Blob blob = new HostBlobStore.Blob((ulong)stmResult.streamId, (ulong)stmResult.bsn, new DisposableAtomFromStream(sPCoordinatedStreamBuffer.GetStream()), BlobChangeFrequency.Unknown, ConvertSPFileStreamTypeToBlobTag((SPFileStreamType)stmResult.type), (Partition == 251) ? BlobCommitType.MultiSessionUpdateBlob : BlobCommitType.CommittedBlob);
							list.Add(blob);
							dispEsc?.Add(blob);
						}
					}
					if (sPSqlCommand.ReturnValue != 0)
					{
						throw SPException.FromWin32(sPSqlCommand.ReturnValue);
					}
				}
				catch (SqlException se)
				{
					throw GetSPExceptionFromSqlException(SqlSession, se);
				}
				if (!m_initedFromNativeCode)
				{
					try
					{
						using (new SPMonitoredScope("SPFileStreamStore.GetBlobsAfterBsn(Wait for stream to fill)", TraceSeverity.Medium, new SPRequestUsageCounter(0), new SPSqlQueryCounter(0), new SPMemoryCounter(SPCoordinatedStreamBufferFactory.LargestMemoryBufferedFile), new SPCPUCycleCounter(), new SPExecutionTimeCounter(500u)))
						{
							foreach (SPCoordinatedStreamBuffer item in list2)
							{
								item.WaitForFullFile();
							}
						}
					}
					catch (Exception innerException)
					{
						throw new ErrorException(new Error(ErrorValue.StoreBusyRetryLater, "Blob fetch failed in GetBlobsAfterBSN."), innerException);
					}
				}
				if (!num.HasValue)
				{
					moreBlobs = false;
				}
				else
				{
					moreBlobs = quotaInBytes <= num2 || num == list.Count;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(5251164u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "Exception : {0}", ex.ToString());
				ULS.PerfmonIncrement(PCID.GetBlobsAfterBSNFail, 1L);
				throw;
			}
			ULS.PerfmonIncrement(PCID.GetBlobsAfterBSNSuccess, 1L);
			return list;
		}
	}

	public void DeleteAllBlobs(bool allowThrow = true)
	{
		try
		{
			List<SPHostBlob> blobsToAdd = new List<SPHostBlob>();
			List<long> bsnsToAddToFile = new List<long>();
			List<long> blobIdsToAddToFile = new List<long>();
			PutBlobs(1L, blobsToAdd, null, bsnsToAddToFile, blobIdsToAddToFile);
		}
		catch (Exception ex)
		{
			if (allowThrow)
			{
				throw;
			}
			ULS.SendTraceTag(2187934u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "DeleteAllBlobs failure ignored. Exception is {0}", ex.ToString());
		}
	}

	public void PutBlobs(long bsnBump, List<SPHostBlob> blobsToAdd, List<long> blobIdsToRemoveFromFile, List<long> bsnsToAddToFile, List<long> blobIdsToAddToFile, bool allowInterleavedPuts = false)
	{
		try
		{
			if (!FilePropertiesAndSqlAvailable)
			{
				throw new InvalidOperationException();
			}
			if (bsnsToAddToFile.Count != blobIdsToAddToFile.Count)
			{
				throw SPUtility.GetStandardArgumentException("bsnsToAddToFile");
			}
			if (bsnBump < 0)
			{
				throw SPUtility.GetStandardArgumentException("bsnBump");
			}
			SPBasePermissions sPBasePermissions = SPBasePermissions.ViewListItems | SPBasePermissions.EditListItems | SPBasePermissions.Open;
			if (sPBasePermissions != (sPBasePermissions & EffectivePermMask))
			{
				SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
			}
			SPFarm local = SPFarm.Local;
			long maxSizePerPartition = long.MaxValue;
			bool flag = true;
			bool flag2 = false;
			bool flag3 = false;
			if (local != null)
			{
				SPContentDatabase sPContentDatabase = local.GetObject(DatabaseId) as SPContentDatabase;
				if (sPContentDatabase != null)
				{
					flag = !sPContentDatabase.SupportsABSForDocStreams;
					maxSizePerPartition = (long)sPContentDatabase.WebApplication.GetMaxFileSizeForExtensionInBytes(SPUtility.GetUrlLeafExtension(ServerRelativeUrl));
					flag2 = sPContentDatabase.SupportsNonContentDirectWriteToAzure;
					flag3 = sPContentDatabase.EnableNonContentDirectWriteToAbs;
				}
			}
			try
			{
				Dictionary<long, AbsBlobInfo> dictionary = null;
				if (blobsToAdd != null && blobsToAdd.Count > 0 && flag2 && flag3 && IsDirectWriteToAzureEnabled(local, DatabaseId, null, Partition))
				{
					dictionary = new Dictionary<long, AbsBlobInfo>();
					foreach (SPHostBlob item in blobsToAdd)
					{
						if (!item.Data.CanSeek)
						{
							ULS.SendTraceTag(7648847u, ULSCat.msoulscat_WSS_Abs, ULSTraceLevel.Monitorable, "Unexpected non seekable stream in PutBlobs.");
						}
						else
						{
							dictionary.Add(item.Id, AbsBlobInfo.ForWrite(new StreamFromBytes(item.DataAtom, 0uL)));
						}
					}
					WriteToAzure(SiteId, dictionary.Values.ToList());
				}
				SPStoredProceduresContent.tvpBSNMetadata2 tvpNewBsnData;
				object tvpStreamData;
				SPStoredProceduresContent.tvpBSNMetadata tvpBsnsAdd;
				SPStoredProceduresContent.tvpBSNMetadata tvpBlobIdsDel;
				using SPSqlCommand sPSqlCommand = GetPutStreamsCommand(allowInterleavedPuts, bsnBump, blobIdsToRemoveFromFile, maxSizePerPartition, flag2, out tvpNewBsnData, out tvpStreamData, out tvpBsnsAdd, out tvpBlobIdsDel);
				foreach (SPHostBlob item2 in blobsToAdd)
				{
					tvpNewBsnData.Add(DocId, Partition, item2.BSN, item2.Id, (byte)item2.Type, (int)item2.Data.Length, item2.ExpirationUTC);
					bool bRemote = false;
					byte[] binaryId = null;
					FileStreamDataRecorder.RecordFileWriteData((ulong)item2.Data.Length);
					if (dictionary != null && dictionary.ContainsKey(item2.Id) && dictionary[item2.Id].Result.ErrorCode == ErrorCodes.Nil)
					{
						AbsBlobInfo absBlobInfo = dictionary[item2.Id];
						UpdateStreamTVP(item2.BSN, null, 0, item2.Data.Length, null, new Guid(absBlobInfo.AbsId), absBlobInfo.AbsInfoBytes, tvpStreamData);
						continue;
					}
					SPCoordinatedStreamBufferFactory.WriteRemote(RbsCollectionId, DatabaseId, item2.Data, ContentStorage.AutoDetect, out bRemote, out binaryId);
					if (bRemote)
					{
						UpdateStreamTVP(item2.BSN, null, 0, item2.Data.Length, binaryId, null, null, tvpStreamData);
						continue;
					}
					Bytes dataAtom = item2.DataAtom;
					int num = 0;
					int num2 = (int)dataAtom.Length;
					int num4;
					do
					{
						int num3 = Math.Min(num2, 64320);
						byte[] array = new byte[num3];
						num4 = dataAtom.ReadIfPossible(num, array, 0, array.Length);
						if (array.Length != num4)
						{
							ULS.SendTraceTag(6350279u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "Stream read to the end unexpectedly. Stream length:[{0}]; totalOffset:[{1}]; expectedResultBufferSize:[{2}]", item2.Data.Position, num, num3);
							throw new EndOfStreamException();
						}
						UpdateStreamTVP(item2.BSN, array, num, num4, null, null, null, tvpStreamData);
						num += num4;
						num2 -= num4;
					}
					while (num4 > 0 && num2 > 0);
				}
				if (blobIdsToRemoveFromFile != null)
				{
					foreach (long item3 in blobIdsToRemoveFromFile)
					{
						tvpBlobIdsDel.Add(Guid.Empty, 0, 0L, item3, 0, 0);
					}
				}
				for (int i = 0; i < bsnsToAddToFile.Count; i++)
				{
					tvpBsnsAdd.Add(Guid.Empty, 0, bsnsToAddToFile[i], blobIdsToAddToFile[i], 0, 0);
				}
				bool bindRequestGuid = SqlSession.BindRequestGuid;
				try
				{
					SqlSession.BindRequestGuid = !flag;
					SqlSession.ExecuteNonQuery(sPSqlCommand);
				}
				finally
				{
					SqlSession.BindRequestGuid = bindRequestGuid;
				}
				if (sPSqlCommand.ReturnValue != 0)
				{
					throw SPException.FromWin32(sPSqlCommand.ReturnValue);
				}
			}
			catch (SqlException se)
			{
				throw GetSPExceptionFromSqlException(SqlSession, se);
			}
			UpdateProperties(CurrentStoreBSN + bsnBump);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4573333u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "Exception : {0}", ex.ToString());
			ULS.PerfmonIncrement(PCID.PutBlobsFail, 1L);
			throw;
		}
		ULS.PerfmonIncrement(PCID.PutBlobsSuccess, 1L);
	}
}
