using System;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using Cobalt;
using Cobalt.AllMetrics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.CoordinatedStreamBuffer;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.Win32;

namespace Microsoft.SharePoint;

internal static class IntegrationUtils
{
	internal static void ConfigureCobaltFilePartition(CobaltFilePartition cobaltFilePartition, HostBlobStore hostBlobStore, BlobStore mrtStore, CobaltFilePartition.Schema schema, bool newFile, Guid newDocId, bool? cellSchemaIsGenericFdaHint = null, CellStorageConfig.AllocateHashesDelegate allocateHashesDelegate = null, CobaltFilePartition.FileDataExclusion fileDataExclusion = CobaltFilePartition.FileDataExclusion.NoExclusion, bool useWaterlineGuidForSerialNumberKnowledge = false, bool computeDataHashes = false, DataHashingMetrics metrics = null, HostMetadataStore metadataStore = null)
	{
		cobaltFilePartition.Configure(null, hostBlobStore, mrtStore, schema, newFile, cellSchemaIsGenericFdaHint, GetCellStorageConfig(hostBlobStore, allocateHashesDelegate, newDocId, safeToReturnUpdatedWaterlinesForPutChanges: true, useWaterlineGuidForSerialNumberKnowledge, notPersistChangeToMainStore: false, computeDataHashes), fileDataExclusion, metrics, metadataStore);
	}

	internal static void ConfigureCobaltFilePartition(CobaltFilePartitionPullCommit cobaltFilePartition, HostBlobStore hostBlobStore, IHostBlobStoreUpdateCallback callback, BlobStore mrtStore, CobaltFilePartition.Schema schema, bool newFile, Guid newDocId, bool? cellSchemaIsGenericFdaHint = null, CellStorageConfig.AllocateHashesDelegate allocateHashesDelegate = null, CobaltFilePartition.FileDataExclusion fileDataExclusion = CobaltFilePartition.FileDataExclusion.NoExclusion, bool safeToReturnUpdatedWaterlinesForPutChanges = true, bool notPersistChangeToMainStore = false, bool computeDataHashes = false, DataHashingMetrics metrics = null, HostMetadataStore metadataStore = null)
	{
		bool computeDataHashes2 = computeDataHashes;
		cobaltFilePartition.Configure(null, hostBlobStore, callback, mrtStore, schema, newFile, cellSchemaIsGenericFdaHint, GetCellStorageConfig(hostBlobStore, allocateHashesDelegate, newDocId, safeToReturnUpdatedWaterlinesForPutChanges, useWaterlineGuidForSerialNumberKnowledge: false, notPersistChangeToMainStore, computeDataHashes2), fileDataExclusion, metrics, metadataStore);
	}

	internal static CellStorageConfig GetCellStorageConfig(HostBlobStore store, CellStorageConfig.AllocateHashesDelegate allocateHashesDelegate, Guid newDocId, bool safeToReturnUpdatedWaterlinesForPutChanges = true, bool useWaterlineGuidForSerialNumberKnowledge = false, bool notPersistChangeToMainStore = false, bool computeDataHashes = false)
	{
		Guid guid = ((!(store is SPHostBlobStore { NewFile: false } sPHostBlobStore)) ? newDocId : sPHostBlobStore.DocumentId);
		CellStorageConfig cellStorageConfig = new CellStorageConfig();
		cellStorageConfig.StoreFragmentSize = 1048576uL;
		cellStorageConfig.WaterlineGuid = new Guid((from b in guid.ToByteArray()
			select (byte)(b ^ 0xFF)).ToArray());
		cellStorageConfig.AllocateHashes = allocateHashesDelegate;
		cellStorageConfig.SafeToReturnUpdatedWaterlinesForPutChanges = safeToReturnUpdatedWaterlinesForPutChanges;
		cellStorageConfig.UseWaterlineGuidForSerialNumberKnowledge = useWaterlineGuidForSerialNumberKnowledge;
		cellStorageConfig.O15SharePointHackMainStoreChangeNotPersisted = notPersistChangeToMainStore;
		cellStorageConfig.ComputeDataHashes = computeDataHashes;
		return cellStorageConfig;
	}

	internal static bool AreHostBlobStoresEqual(SPHostBlobStore store1, SPHostBlobStore store2)
	{
		if (store1.DocumentId == store2.DocumentId && store1.HistoricalVersion == store2.HistoricalVersion && store1.Level == store2.Level)
		{
			ULS.SendTraceTag(800416u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Equal blob stores: DocId({2}) Version({0}) Level({1})", store1.HistoricalVersion, store1.Level, store1.DocumentId);
			return true;
		}
		ULS.SendTraceTag(815125u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Different blob stores: DocId({4}, {5}) Version({0}, {1}) Level({2}, {3})", store1.HistoricalVersion, store2.HistoricalVersion, store1.Level, store2.Level, store1.DocumentId, store2.DocumentId);
		return false;
	}

	public static SPFileStreamSchema ConvertToSPSchema(CobaltFilePartition.Schema fileSchema, SPFileStreamSchema cellSchema, HostBlobStoreSchema hostBlobStoreSchema)
	{
		if (!cellSchema.IsCellSchema())
		{
			throw new ArgumentException("Incorrect cell schema parameter for ConvertToSPSchema.");
		}
		SPFileStreamSchema sPFileStreamSchema;
		switch (fileSchema)
		{
		case CobaltFilePartition.Schema.StreamBlobVirtual:
			sPFileStreamSchema = SPFileStreamSchema.FileSchemaNoStream;
			break;
		case CobaltFilePartition.Schema.StreamBlob:
			sPFileStreamSchema = SPFileStreamSchema.FileSchemaNative;
			break;
		case CobaltFilePartition.Schema.ShreddedCobalt:
			sPFileStreamSchema = SPFileStreamSchema.FileSchemaShredded;
			break;
		default:
		{
			string message = string.Format(CultureInfo.InvariantCulture, "Trying to convert unknown Cobalt file schema {0}", new object[1] { fileSchema });
			throw CreateAndLogCriticalErrorException(ErrorValue.UnspecifiedHostImplementationError, message);
		}
		}
		sPFileStreamSchema |= cellSchema;
		switch (hostBlobStoreSchema)
		{
		case HostBlobStoreSchema.PreBeta1Tagging:
			return sPFileStreamSchema;
		case HostBlobStoreSchema.RtmTagging:
			return sPFileStreamSchema | SPFileStreamSchema.HostBlobStoreSchemaRtmTagging;
		default:
		{
			string message2 = string.Format(CultureInfo.InvariantCulture, "Trying to convert unknown Cobalt host blob store schema {0}", new object[1] { hostBlobStoreSchema });
			throw CreateAndLogCriticalErrorException(ErrorValue.UnspecifiedHostImplementationError, message2);
		}
		}
	}

	internal static SPFileStreamType ConvertBlobTagToSPFileStreamType(BlobTag blobTag, HostBlobStoreSchema sourceHostBlobStoreSchema)
	{
		if (sourceHostBlobStoreSchema == HostBlobStoreSchema.PreBeta1Tagging)
		{
			if (blobTag == BlobTag.LeafOrOdbData)
			{
				return SPFileStreamType.LeafData;
			}
			return SPFileStreamType.NeedForFullFile;
		}
		return blobTag switch
		{
			BlobTag.LeafOrOdbData => SPFileStreamType.LeafOrOdbData, 
			BlobTag.General => SPFileStreamType.NeedForFullFile2, 
			BlobTag.HashedData => SPFileStreamType.HashedData, 
			BlobTag.HashedData | BlobTag.LeafOrOdbData => SPFileStreamType.HashedLeafOrOdbData, 
			_ => SPFileStreamType.NeedForFullFile2, 
		};
	}

	internal static BlobTag ConvertSPFileStreamTypeToBlobTag(SPFileStreamType byteTag, HostBlobStoreSchema sourceHostBlobStoreSchema)
	{
		if (sourceHostBlobStoreSchema == HostBlobStoreSchema.PreBeta1Tagging)
		{
			return byteTag switch
			{
				SPFileStreamType.LeafData => BlobTag.LeafOrOdbData, 
				_ => BlobTag.General, 
			};
		}
		return byteTag switch
		{
			SPFileStreamType.LeafOrOdbData => BlobTag.LeafOrOdbData, 
			SPFileStreamType.HashedData => BlobTag.HashedData, 
			SPFileStreamType.HashedLeafOrOdbData => BlobTag.HashedData | BlobTag.LeafOrOdbData, 
			_ => BlobTag.General, 
		};
	}

	internal static ILockBytes CreateEmptyLockBytes(long cbHint, DisposalEscrow disposalEscrow = null)
	{
		SPCoordinatedStreamBuffer sPCoordinatedStreamBuffer = SPCoordinatedStreamBufferFactory.CreateEmptyRaw(cbHint);
		sPCoordinatedStreamBuffer.SetFullFileFilled();
		ILockBytes lockBytes = sPCoordinatedStreamBuffer.GetLockBytes();
		disposalEscrow?.Add(new DisposableLockBytes(lockBytes));
		return lockBytes;
	}

	internal unsafe static void CopyLockBytes(ILockBytes src, ILockBytes dest)
	{
		byte[] array = new byte[64320];
		GCHandle gCHandle = GCHandle.Alloc(array, GCHandleType.Pinned);
		try
		{
			using (SPMonitoredScopeFactory.Create(0u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "CopyLockBytes: Copy"))
			{
				int num = 0;
				uint pcbRead;
				do
				{
					src.ReadAt(num, (byte*)(void*)gCHandle.AddrOfPinnedObject(), (uint)array.Length, out pcbRead);
					if (pcbRead != 0)
					{
						dest.WriteAt(num, (byte*)(void*)gCHandle.AddrOfPinnedObject(), pcbRead, out var pcbWritten);
						num += (int)pcbWritten;
					}
				}
				while (pcbRead != 0);
			}
		}
		finally
		{
			using (SPMonitoredScopeFactory.Create(0u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "CopyLockBytes: Free buffer"))
			{
				gCHandle.Free();
			}
		}
	}

	internal static ErrorException CreateAndLogCriticalErrorException(ErrorValue error, string message)
	{
		ULS.SendTraceTag(2413905u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.High, message);
		return new ErrorException(error, message);
	}

	private static RegistryKey GetRootOptionsKey()
	{
		return Registry.LocalMachine.OpenSubKey("Software\\Microsoft\\Office\\15.0\\Common\\Internet") ?? Registry.LocalMachine.CreateSubKey("Software\\Microsoft\\Office\\15.0\\Common\\Internet");
	}

	private static bool GetBoolOption(string name, bool defaultValue = false)
	{
		RegistryKey rootOptionsKey = GetRootOptionsKey();
		if (rootOptionsKey == null)
		{
			return defaultValue;
		}
		return rootOptionsKey.GetValue(name)?.Equals(1) ?? defaultValue;
	}

	public static bool DisableForceDisposeAssert()
	{
		return GetBoolOption("DisableForceDisposeAssert");
	}

	public static CobaltFilePartition.Schema GetTargetFileSchema()
	{
		SPFarm local = SPFarm.Local;
		if (local != null && local.ServerDebugFlags.Contains(1))
		{
			return CobaltFilePartition.Schema.StreamBlob;
		}
		return CobaltFilePartition.Schema.ShreddedCobalt;
	}

	public static int GetTargetBlobSize()
	{
		SPWebService contentService = SPWebService.ContentService;
		if (contentService != null)
		{
			return contentService.FileWriteChunkSize;
		}
		return 64320;
	}

	public static object TestApiCreateHostBlobStore(SPFileStreamStore store, DisposalEscrow disposalEscrow)
	{
		return new SPFileStreamHostBlobStore(store, disposalEscrow);
	}

	public static object TestApiCreateCobaltStream(CobaltFilePartitionPullCommit cobaltFilePartitionPullCommit, string userAgent)
	{
		return new CobaltStream(cobaltFilePartitionPullCommit, userAgent);
	}
}
