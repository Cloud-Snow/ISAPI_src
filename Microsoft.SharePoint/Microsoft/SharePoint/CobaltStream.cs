using System;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices.ComTypes;
using Cobalt;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.CoordinatedStreamBuffer;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal class CobaltStream : Microsoft.SharePoint.CoordinatedStreamBuffer.ILockBytes, IDisposable, Microsoft.SharePoint.CoordinatedStreamBuffer.IClose
{
	private const uint MinimalStreamSizeToEnableHashing = 65536u;

	private IDisposable m_scope;

	private string m_userAgent;

	private CobaltFilePartition m_cobaltFilePartition;

	private bool m_wantPullCommit = true;

	private SPHostBlobStore m_hostBlobStore;

	private Microsoft.SharePoint.CoordinatedStreamBuffer.ILockBytes m_ilb;

	private bool m_copyOnFirstWrite;

	private SeedingBlobs m_seedingBlobs;

	private DisposalEscrow m_disposalEscrow = new DisposalEscrow("CobaltStream");

	private Metrics m_metrics;

	private BranchCacheInstance m_branchCacheInstance;

	private bool m_modifiedSinceConstruction;

	private ExtendedGuid m_streamId = CobaltFilePartition.ContentStreamId;

	public Metrics Metrics => m_metrics;

	internal bool DisposingOrDisposed { get; private set; }

	internal SPMonitoredScope Scope => m_scope as SPMonitoredScope;

	public long Length
	{
		get
		{
			Stat(out var statStorage, STATFLAG.NONAME);
			return statStorage.cbSize;
		}
	}

	public ulong MaxBsnBeforeAnyModification { get; private set; }

	public bool SetExtendedCoherencyCheck => m_cobaltFilePartition.ExtendedCoherencyMode;

	static CobaltStream()
	{
		HostServices.Singleton = CobaltCoreHostServices.Instance;
	}

	public CobaltStream(SPHostBlobStore hostBlobsStore, string userAgent)
		: this(hostBlobsStore, userAgent, CobaltFilePartition.ContentStreamId, wantPullCommit: true)
	{
	}

	public CobaltStream(SPHostBlobStore hostBlobsStore, string userAgent, ExtendedGuid streamId, bool wantPullCommit)
	{
		using (new PushDisposalEscrow(m_disposalEscrow))
		{
			m_wantPullCommit = wantPullCommit;
			m_streamId = streamId;
			m_hostBlobStore = hostBlobsStore;
			MaxBsnBeforeAnyModification = m_hostBlobStore.CurrentStoreBsn;
			m_hostBlobStore.ConfigureDisposal(m_disposalEscrow);
			m_userAgent = userAgent;
		}
		m_scope = SPMonitoredScopeFactory.Create(316811u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "CobaltStream(SPHostBlobStore)", SPFlexibleMonitoredScope.SPMonitoredScopeOutputFlags.ULS, new SPExecutionTimeCounter(500u), new SPSqlQueryCounter());
	}

	public CobaltStream(SPHostBlobStore hostBlobStore, Microsoft.SharePoint.CoordinatedStreamBuffer.ILockBytes ilb, bool copyOnFirstWrite, bool disposeIlb, string userAgent)
		: this(hostBlobStore, userAgent)
	{
		using (new PushDisposalEscrow(m_disposalEscrow))
		{
			if (m_wantPullCommit)
			{
				m_cobaltFilePartition = new CobaltFilePartitionPullCommit(deferredAccess: true, m_disposalEscrow);
			}
			else
			{
				m_cobaltFilePartition = new CobaltFilePartition(deferredAccess: true, m_disposalEscrow);
			}
			if (m_hostBlobStore.CurrentStreamLength != 0)
			{
				m_cobaltFilePartition.PrimeCachedFileLength(m_hostBlobStore.CurrentStreamLength);
			}
			m_cobaltFilePartition.SetStream(m_streamId, new BytesFromLockBytes(ilb), out m_metrics);
			m_ilb = ilb;
			m_copyOnFirstWrite = copyOnFirstWrite;
			if (disposeIlb)
			{
				m_disposalEscrow.Add(new DisposableLockBytes(ilb));
			}
		}
	}

	public CobaltStream(CobaltFilePartitionPullCommit cobaltFilePartition, string userAgent)
	{
		using (new PushDisposalEscrow(m_disposalEscrow))
		{
			if (!cobaltFilePartition.Configured)
			{
				throw new ArgumentException("CobaltStream can only be constructed from a CobaltFilePartition that's already configured.");
			}
			m_cobaltFilePartition = cobaltFilePartition;
			m_hostBlobStore = m_cobaltFilePartition.BaseHostBlobStore as SPHostBlobStore;
			MaxBsnBeforeAnyModification = m_cobaltFilePartition.BaseHostBlobStore.CurrentStoreBsn;
			SetPrivateLockBytes();
			m_userAgent = userAgent;
		}
		m_scope = SPMonitoredScopeFactory.Create(316812u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "CobaltStream(CobaltFilePartitionPullCommit)", SPFlexibleMonitoredScope.SPMonitoredScopeOutputFlags.ULS, new SPExecutionTimeCounter(500u), new SPSqlQueryCounter());
	}

	public unsafe int WriteAt(long offset, byte* pv, uint cb, out uint pcbWritten)
	{
		using (SPMonitoredScopeFactory.CreateWithSpecificParent(2151308u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "CobaltStream.WriteAt({0}, {1})", new object[2] { offset, cb }), SPFlexibleMonitoredScope.SPMonitoredScopeOutputFlags.ULS, Scope, new SPExecutionTimeCounter(150u), new SPSqlQueryCounter(3)))
		{
			try
			{
				using (new PushDisposalEscrow(m_disposalEscrow))
				{
					pcbWritten = 0u;
					if (cb == 0)
					{
						return 0;
					}
					EnsureStreamConfigured(isWrite: true);
					m_modifiedSinceConstruction = true;
					return m_ilb.WriteAt(offset, pv, cb, out pcbWritten);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2151633u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.High, "Failed in CobaltStream.LockBytes: {0}", ex);
				throw new SPException(ex.Message, ex);
			}
		}
	}

	public unsafe int ReadAt(long offset, byte* pv, uint cb, out uint pcbRead)
	{
		using (SPMonitoredScopeFactory.CreateWithSpecificParent(381129u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "CobaltStream.ReadAt({0}, {1})", new object[2] { offset, cb }), SPFlexibleMonitoredScope.SPMonitoredScopeOutputFlags.ULS, Scope, new SPExecutionTimeCounter(150u), new SPSqlQueryCounter(3)))
		{
			try
			{
				using (new PushDisposalEscrow(m_disposalEscrow))
				{
					EnsureStreamConfigured(isWrite: false);
					return m_ilb.ReadAt(offset, pv, cb, out pcbRead);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2151634u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.High, "Failed in CobaltStream.LockBytes: {0}", ex);
				throw new SPException(ex.Message, ex);
			}
		}
	}

	public void Flush()
	{
		try
		{
			using (SPMonitoredScopeFactory.Create(0u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "CobaltStream.Flush"))
			{
				using (new PushDisposalEscrow(m_disposalEscrow))
				{
					EnsureStreamConfigured(isWrite: false);
					m_ilb.Flush();
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2151635u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.High, "Failed in CobaltStream.LockBytes: {0}", ex);
			throw new SPException(ex.Message, ex);
		}
	}

	public void SetSize(long cb)
	{
		try
		{
			using (new PushDisposalEscrow(m_disposalEscrow))
			{
				EnsureStreamConfigured(isWrite: true);
				m_modifiedSinceConstruction = true;
				m_ilb.SetSize(cb);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2151636u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.High, "Failed in CobaltStream.LockBytes: {0}", ex);
			throw new SPException(ex.Message, ex);
		}
	}

	public int LockRegion(long offset, ulong cb, LOCKTYPE lockType)
	{
		try
		{
			using (new PushDisposalEscrow(m_disposalEscrow))
			{
				EnsureStreamConfigured(isWrite: false);
				return m_ilb.LockRegion(offset, cb, lockType);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2151637u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.High, "Failed in CobaltStream.LockBytes: {0}", ex);
			throw new SPException(ex.Message, ex);
		}
	}

	public int UnlockRegion(long offset, ulong cb, LOCKTYPE lockType)
	{
		try
		{
			using (new PushDisposalEscrow(m_disposalEscrow))
			{
				EnsureStreamConfigured(isWrite: false);
				return m_ilb.UnlockRegion(offset, cb, lockType);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2151638u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.High, "Failed in CobaltStream.LockBytes: {0}", ex);
			throw new SPException(ex.Message, ex);
		}
	}

	public void Stat(out STATSTG statStorage, STATFLAG flags)
	{
		try
		{
			using (new PushDisposalEscrow(m_disposalEscrow))
			{
				EnsureStreamConfigured(isWrite: false);
				m_ilb.Stat(out statStorage, flags);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2151639u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.High, "Failed in CobaltStream.LockBytes: {0}", ex);
			throw new SPException(ex.Message, ex);
		}
	}

	public Stream GetStream()
	{
		using (new PushDisposalEscrow(m_disposalEscrow))
		{
			EnsureStreamConfigured(isWrite: false);
			DisposalEscrow disposalEscrow = new DisposalEscrow("External call to CobaltStream.GetStream");
			disposalEscrow.Add(this);
			StreamDisposalWrapper streamDisposalWrapper = new StreamDisposalWrapper(new StreamFromBytes(new BytesFromLockBytes(this), 0uL), disposalEscrow);
			m_disposalEscrow.Add(streamDisposalWrapper);
			return streamDisposalWrapper;
		}
	}

	public CobaltOutput PullCommitChanges(ulong currentStoreBsn)
	{
		using (new PushDisposalEscrow(m_disposalEscrow))
		{
			EnsureStreamConfigured(isWrite: false);
			EnsureCobaltFileConfigured();
			if (!(m_cobaltFilePartition is CobaltFilePartitionPullCommit { LastObservedCellSchemaIsGenericFda: not null, LastObservedCellSchemaIsGenericFda: var lastObservedCellSchemaIsGenericFda } cobaltFilePartitionPullCommit))
			{
				throw IntegrationUtils.CreateAndLogCriticalErrorException(ErrorValue.UnspecifiedHostImplementationError, "no known cell schema at commit");
			}
			SPFileStreamSchema newCellSchema = ((!lastObservedCellSchemaIsGenericFda.Value) ? ((!(cobaltFilePartitionPullCommit.CellSchemaId == CellStorageUsageConstants.OnenoteTocCellSchemaId)) ? SPFileStreamSchema.CellSchemaIsNonGenericFda : SPFileStreamSchema.CellSchemaIsOneNoteToc) : SPFileStreamSchema.FileSchemaNoStream);
			cobaltFilePartitionPullCommit.CommitChanges(out var putBlobs, out var deleteBlobs, out var commitMultiSessionUpdateBlobs, out var deleteAllExistingState, out var bsnFinish, out var transactionContext, currentStoreBsn);
			using (new LogScope(Log.Tag.Host, Log.Level.Verbose, "Commit Metrics"))
			{
				cobaltFilePartitionPullCommit.GetMetrics().WriteToLog(Log.Tag.Host, Log.Level.Verbose);
			}
			m_metrics = cobaltFilePartitionPullCommit.GetMetrics();
			m_ilb = null;
			foreach (HostBlobStore.Blob item in putBlobs)
			{
				if (item.HostBlobId <= currentStoreBsn && !deleteBlobs.Contains(item.HostBlobId) && CurrentStoreSchema() != CobaltFilePartition.Schema.StreamBlob)
				{
					deleteBlobs.Add(item.HostBlobId);
				}
			}
			HostBlobStoreSchema newBlobStoreSchema = ((m_hostBlobStore.NewFile || m_hostBlobStore.SourceFileSchema == CobaltFilePartition.Schema.StreamBlobVirtual || m_hostBlobStore.SourceFileSchema == CobaltFilePartition.Schema.StreamBlob) ? HostBlobStoreSchema.RtmTagging : m_hostBlobStore.SourceHostBlobStoreSchema);
			if (!m_modifiedSinceConstruction)
			{
				if (MaxBsnBeforeAnyModification > bsnFinish)
				{
					Log.Write(Log.Tag.Host, Log.Level.Error, "The commited bsn {0} is less than the initial bsn {1}", bsnFinish, MaxBsnBeforeAnyModification);
				}
				MaxBsnBeforeAnyModification = bsnFinish;
			}
			return new CobaltOutput(GetTargetFileSchema(), newCellSchema, newBlobStoreSchema, putBlobs, deleteBlobs, commitMultiSessionUpdateBlobs, deleteAllExistingState, bsnFinish, transactionContext == TransactionContext.FinalMultiSession);
		}
	}

	public bool PullCommitRequestedNewVersionCreation()
	{
		if (m_cobaltFilePartition is CobaltFilePartitionPullCommit cobaltFilePartitionPullCommit)
		{
			StoreBase.StoreUpdateOptions storeUpdateOptions = cobaltFilePartitionPullCommit.GetStoreUpdateOptions();
			if (storeUpdateOptions != null)
			{
				return storeUpdateOptions.RequestNewVersionOnUpdate;
			}
		}
		return false;
	}

	public void CommitChanges()
	{
		using (new PushDisposalEscrow(m_disposalEscrow))
		{
			EnsureStreamConfigured(isWrite: false);
			EnsureCobaltFileConfigured();
			m_cobaltFilePartition.CommitChanges();
		}
	}

	internal void CopyFromStream(Stream data)
	{
		using (new PushDisposalEscrow(m_disposalEscrow))
		{
			EnsureStreamConfigured(isWrite: true);
			m_modifiedSinceConstruction = true;
			m_cobaltFilePartition.SetStream(m_streamId, new BytesFromStream(data));
		}
	}

	public void StartExtendedCoherencyMode()
	{
		using (new PushDisposalEscrow(m_disposalEscrow))
		{
			EnsureStreamConfigured(isWrite: false);
			EnsureCobaltFileConfigured();
			m_cobaltFilePartition.StartExtendedCoherencyMode(okIfNotSupported: true);
		}
	}

	public void FinishExtendedCoherencyMode()
	{
		using (new PushDisposalEscrow(m_disposalEscrow))
		{
			EnsureStreamConfigured(isWrite: false);
			m_cobaltFilePartition.FinishExtendedCoherencyMode(okIfNotSupported: true);
		}
	}

	public void AddBlobToPreseedingList(byte partition, SPHostBlob blob)
	{
		if (m_seedingBlobs == null)
		{
			return;
		}
		Atom data = Atom.CreateFromStream(blob.Data);
		HostBlobStore.Blob blob2 = new HostBlobStore.Blob((ulong)blob.Id, (ulong)blob.BSN, data, BlobChangeFrequency.Unknown, m_hostBlobStore.ConvertSPFileStreamTypeToBlobTag(blob.Type), (partition == 251) ? BlobCommitType.MultiSessionUpdateBlob : BlobCommitType.CommittedBlob);
		try
		{
			m_seedingBlobs.AddBlob(blob2);
		}
		finally
		{
			m_disposalEscrow.Add(blob);
			m_disposalEscrow.Add(blob2);
		}
	}

	public void ConfigureSeedingBlobs(PrefetchResult prefetchResult)
	{
		m_seedingBlobs = new SeedingBlobs();
		m_seedingBlobs.Configure(prefetchResult);
	}

	public void Close()
	{
		Dispose();
	}

	public void Dispose()
	{
		if (!DisposingOrDisposed)
		{
			DisposingOrDisposed = true;
			m_seedingBlobs = null;
			m_hostBlobStore = null;
			m_ilb = null;
			if (m_disposalEscrow != null)
			{
				m_disposalEscrow.Dispose();
			}
			m_disposalEscrow = null;
			if (m_scope != null)
			{
				m_scope.Dispose();
				m_scope = null;
			}
		}
	}

	private void SetPrivateLockBytes()
	{
		bool flag = false;
		if (m_cobaltFilePartition.CellSchemaId.HasValue)
		{
			flag = m_cobaltFilePartition.CellSchemaId.Value == CellStorageUsageConstants.OnenoteTocCellSchemaId;
		}
		else if (m_hostBlobStore != null)
		{
			flag = m_hostBlobStore.SourceCellSchema == SPFileStreamSchema.CellSchemaIsOneNoteToc;
		}
		Bytes bytes = (flag ? OneNoteTocFile.GetStream(m_cobaltFilePartition) : m_cobaltFilePartition.GetStream(m_streamId));
		m_ilb = new LockBytesFromBytes(bytes);
	}

	private void ConfigureShredded(HostBlobStore hostBlobStore, IHostBlobStoreUpdateCallback callback, CobaltFilePartition.Schema schema, bool cellSchemaIsGenericFda, ulong currentStreamLength, bool isTocFile)
	{
		CobaltFilePartition cobaltFilePartition = (m_wantPullCommit ? new CobaltFilePartitionPullCommit(deferredAccess: false, m_disposalEscrow) : new CobaltFilePartition(deferredAccess: false, m_disposalEscrow));
		if (currentStreamLength != 0 && !isTocFile)
		{
			cobaltFilePartition.PrimeCachedFileLength(currentStreamLength);
		}
		CobaltFilePartition.FileDataExclusion fileDataExclusion = (SPUtility.IsSearchRequest(m_userAgent) ? CobaltFilePartition.FileDataExclusion.ExcludeObjectDataBlob : CobaltFilePartition.FileDataExclusion.NoExclusion);
		if (m_wantPullCommit)
		{
			CobaltFilePartitionPullCommit cobaltFilePartition2 = cobaltFilePartition as CobaltFilePartitionPullCommit;
			bool newFile = m_hostBlobStore.NewFile;
			Guid empty = Guid.Empty;
			bool? cellSchemaIsGenericFdaHint = cellSchemaIsGenericFda;
			CobaltFilePartition.FileDataExclusion fileDataExclusion2 = fileDataExclusion;
			IntegrationUtils.ConfigureCobaltFilePartition(cobaltFilePartition2, hostBlobStore, callback, null, schema, newFile, empty, cellSchemaIsGenericFdaHint, BranchCacheInstance.CreateHashGenerationDelegate(m_disposalEscrow, out m_branchCacheInstance), fileDataExclusion2, safeToReturnUpdatedWaterlinesForPutChanges: true, notPersistChangeToMainStore: false, cellSchemaIsGenericFda && !SPFarm.CheckFlag(ServerDebugFlags.DisableXorHash));
		}
		else
		{
			IntegrationUtils.ConfigureCobaltFilePartition(cobaltFilePartition, hostBlobStore, null, schema, m_hostBlobStore.NewFile, Guid.Empty, cellSchemaIsGenericFda, BranchCacheInstance.CreateHashGenerationDelegate(m_disposalEscrow, out m_branchCacheInstance), fileDataExclusion, useWaterlineGuidForSerialNumberKnowledge: false, cellSchemaIsGenericFda && !SPFarm.CheckFlag(ServerDebugFlags.DisableXorHash));
		}
		m_cobaltFilePartition = cobaltFilePartition;
		SetPrivateLockBytes();
		m_copyOnFirstWrite = false;
	}

	private void EnsureStreamConfigured(bool isWrite)
	{
		if (DisposingOrDisposed)
		{
			throw new InvalidOperationException("Attempt to reuse a disposed CobaltStream.");
		}
		if (m_seedingBlobs != null)
		{
			HostBlobStore hostBlobStore;
			if (m_seedingBlobs.Count > 0)
			{
				if (!m_seedingBlobs.ExcludeFilter.HasValue)
				{
					throw new InvalidDataException("Missing an exclude filter type.");
				}
				HostBlobStorePreSeeded hostBlobStorePreSeeded = new HostBlobStorePreSeeded(m_hostBlobStore);
				hostBlobStorePreSeeded.Seed(m_seedingBlobs.GetBlobs(), m_seedingBlobs.ExcludeFilter.Value, 0uL, m_seedingBlobs.GetMaxBsn());
				hostBlobStore = hostBlobStorePreSeeded;
			}
			else
			{
				hostBlobStore = m_hostBlobStore;
			}
			ConfigureShredded(hostBlobStore, m_hostBlobStore, m_hostBlobStore.SourceFileSchema, m_hostBlobStore.SourceCellSchemaIsGenericFda, m_hostBlobStore.CurrentStreamLength, m_hostBlobStore.SourceCellSchema == SPFileStreamSchema.CellSchemaIsOneNoteToc);
			m_seedingBlobs = null;
			ConfigureBranchCache();
		}
		if (isWrite)
		{
			EnsureCopyOnFirstWrite();
		}
		if (m_ilb == null)
		{
			bool flag = !SPFarm.CheckFlag(ServerDebugFlags.DisableOfficeMain12752Fix);
			ConfigureShredded(m_hostBlobStore, m_hostBlobStore, flag ? CurrentStoreSchema() : GetTargetFileSchema(), m_hostBlobStore.SourceCellSchemaIsGenericFda, m_hostBlobStore.CurrentStreamLength, m_hostBlobStore.SourceCellSchema == SPFileStreamSchema.CellSchemaIsOneNoteToc);
		}
	}

	private void EnsureCobaltFileConfigured()
	{
		if (m_hostBlobStore != null)
		{
			bool flag = false;
			if (!m_cobaltFilePartition.Configured)
			{
				CobaltFilePartition.Schema schema = (m_hostBlobStore.NewFile ? GetTargetFileSchema() : CurrentStoreSchema());
				IntegrationUtils.ConfigureCobaltFilePartition(m_cobaltFilePartition as CobaltFilePartitionPullCommit, m_hostBlobStore, m_hostBlobStore, null, schema, m_hostBlobStore.NewFile, Guid.Empty, null, BranchCacheInstance.CreateHashGenerationDelegate(m_disposalEscrow, out m_branchCacheInstance), CobaltFilePartition.FileDataExclusion.NoExclusion, safeToReturnUpdatedWaterlinesForPutChanges: true, notPersistChangeToMainStore: false, !SPFarm.CheckFlag(ServerDebugFlags.DisableXorHash));
				flag = true;
				ConfigureBranchCache();
			}
			if (m_cobaltFilePartition.ConvertToSchema(GetTargetFileSchema()))
			{
				flag = true;
			}
			if (flag)
			{
				SetPrivateLockBytes();
			}
		}
	}

	private void EnsureCopyOnFirstWrite()
	{
		if (m_copyOnFirstWrite)
		{
			Microsoft.SharePoint.CoordinatedStreamBuffer.ILockBytes lockBytes = IntegrationUtils.CreateEmptyLockBytes(Length, m_disposalEscrow);
			IntegrationUtils.CopyLockBytes(m_ilb, lockBytes);
			m_ilb = lockBytes;
			m_cobaltFilePartition.SetStream(m_streamId, new BytesFromLockBytes(m_ilb), out m_metrics);
			m_copyOnFirstWrite = false;
		}
	}

	private CobaltFilePartition.Schema CurrentStoreSchema()
	{
		return m_hostBlobStore.SourceFileSchema;
	}

	internal CobaltFilePartition.Schema GetTargetFileSchema()
	{
		return m_hostBlobStore.TargetFileSchema;
	}

	internal SPHostBlobStore GetSPHostBlobStore()
	{
		return m_hostBlobStore;
	}

	internal byte[] GetFileHash(out bool success, DataHashComputeOption dataHashComputeOption = DataHashComputeOption.ComputeNothing)
	{
		if (m_cobaltFilePartition == null)
		{
			throw new InvalidOperationException("Can't compute file hash before the CobaltFilePartition has been configured");
		}
		return m_cobaltFilePartition.GetFileHash(out success, dataHashComputeOption);
	}

	internal void ConfigureReadOnlyeContentPartitionHostBlobStore(SPFileInfo fileInfo, bool initedFromNativeCode)
	{
		if (m_hostBlobStore != null)
		{
			throw new InvalidOperationException("Can only use an intermediate host blob store if one doesn't already exist.");
		}
		m_hostBlobStore = new SPReadOnlyHostBlobStore(m_cobaltFilePartition.BaseHostBlobStore, fileInfo, initedFromNativeCode);
	}

	private void ConfigureBranchCache()
	{
		if (m_branchCacheInstance != null && m_hostBlobStore.InitedFromNativeCode && Length < 65536)
		{
			m_branchCacheInstance.MinSizeInBytesToHash = long.MaxValue;
		}
	}
}
