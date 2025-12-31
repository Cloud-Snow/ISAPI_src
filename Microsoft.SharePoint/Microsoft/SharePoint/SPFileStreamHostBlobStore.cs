using System;
using System.Collections.Generic;
using System.Linq;
using Cobalt;
using Cobalt.AllMetrics;

namespace Microsoft.SharePoint;

internal sealed class SPFileStreamHostBlobStore : SPHostBlobStore
{
	public class Config
	{
		public bool AllowInterleavedPuts { get; set; }
	}

	private sealed class UpdateImpl : Update
	{
		private SPFileStreamHostBlobStore m_blobStore;

		private List<SPHostBlob> m_pendingBlobs = new List<SPHostBlob>();

		private List<long> m_pendingBlobIds = new List<long>();

		private List<long> m_pendingDeletes = new List<long>();

		private bool m_deleteAllExistingState;

		private DisposalEscrow m_disposalEscrow;

		private StoreBase.StoreUpdateOptions m_options;

		private bool m_allowInterleavedPuts;

		private readonly HostBlobStoreMetrics m_metrics = new HostBlobStoreMetrics();

		public override ulong StartBsn => m_blobStore.GetStartBsn(base.TransactionContext);

		public UpdateImpl(SPFileStreamHostBlobStore blobStore, DisposalEscrow disposalEscrow, bool allowInterleavedPuts, StoreBase.StoreUpdateOptions options)
			: base(options)
		{
			m_blobStore = blobStore;
			m_disposalEscrow = disposalEscrow;
			m_allowInterleavedPuts = allowInterleavedPuts;
			m_options = options;
		}

		public override ulong GetTargetBlobSize(BlobChangeFrequency freq)
		{
			return m_blobStore.GetTargetBlobSize(freq);
		}

		public override HostBlobAllocation AllocateBlob(BlobChangeFrequency freq, BlobTag tag)
		{
			return m_blobStore.AllocateBlob(freq, tag, base.TransactionContext);
		}

		public override Blob PutBlob(ulong hostBlobId, Atom data, BlobChangeFrequency changeFrequency, BlobTag tag)
		{
			if (m_pendingBlobIds.Contains((long)hostBlobId) || m_pendingDeletes.Contains((long)hostBlobId))
			{
				throw new ArgumentException("Specified hostBlobId is already pending update or deletion");
			}
			m_pendingBlobIds.Add((long)hostBlobId);
			DateTime? uTCExpirationDateForPartition = SPFileStreamStore.GetUTCExpirationDateForPartition(m_blobStore.FileStreamStore.Partition);
			Blob blob = new Blob(hostBlobId, AllocateBsn(), data, changeFrequency, tag, (m_blobStore.FileStreamStore != null && m_blobStore.FileStreamStore.Partition == 251) ? BlobCommitType.MultiSessionUpdateBlob : BlobCommitType.CommittedBlob);
			SPHostBlob sPHostBlob = new SPHostBlob((long)blob.Bsn, (long)blob.HostBlobId, data, m_blobStore.ConvertBlobTagToSPFileStreamType(blob.Tag), uTCExpirationDateForPartition);
			m_disposalEscrow.Add(sPHostBlob);
			m_pendingBlobs.Add(sPHostBlob);
			if (blob.CommitType != BlobCommitType.MultiSessionUpdateBlob)
			{
				m_metrics.WrittenBlobs++;
				m_metrics.WrittenBlobBytes += (ulong)data.Length;
				m_metrics.EffectiveWrittenBlobBytes += HostBlobStoreMetricsExt.GetEffectiveSize((ulong)data.Length, GetTargetBlobSize(changeFrequency));
			}
			else
			{
				m_metrics.CommittedMultiSessionUpdateBlobs++;
			}
			return blob;
		}

		public override void CommitMultiSessionUpdateBlob(ulong hostBlobId)
		{
			throw new NotImplementedException();
		}

		public override void DeleteBlob(ulong hostBlobId)
		{
			if (m_pendingBlobIds.Contains((long)hostBlobId) || m_pendingDeletes.Contains((long)hostBlobId))
			{
				throw new ArgumentException("Specified hostBlobId is already pending update or deletion");
			}
			m_pendingDeletes.Add((long)hostBlobId);
			m_metrics.DeletedBlobs++;
		}

		public override void DeleteAllExistingState()
		{
			m_deleteAllExistingState = true;
		}

		public override ulong AllocateBsn()
		{
			return m_blobStore.AllocateBsn(base.TransactionContext);
		}

		protected override void OnCommit(out ulong bsnStart, out ulong bsnFinish)
		{
			try
			{
				List<long> list = new List<long>();
				foreach (SPHostBlob pendingBlob in m_pendingBlobs)
				{
					list.Add(pendingBlob.BSN);
					if ((ulong)pendingBlob.Id <= StartBsn && !m_pendingDeletes.Contains(pendingBlob.Id))
					{
						m_pendingDeletes.Add(pendingBlob.Id);
					}
				}
				m_blobStore.FileStreamStore.PutBlobs((long)(m_blobStore.CurrentStoreBsn - StartBsn), m_pendingBlobs, m_deleteAllExistingState ? null : m_pendingDeletes, list, m_pendingBlobIds, m_allowInterleavedPuts);
				bsnStart = m_blobStore.GetStartBsn(base.TransactionContext);
				bsnFinish = m_blobStore.CurrentStoreBsn;
				m_metrics.Roundtrips++;
				m_metrics.Updates++;
				m_blobStore.m_metrics.AddFrom(m_metrics);
				if (m_allowInterleavedPuts)
				{
					m_blobStore.Zombie();
				}
				Zombie();
			}
			catch (Exception ex)
			{
				Error error = CobaltCoreHostServices.Instance.MapExceptionToCobaltError(ex);
				if (error.ErrorValue == ErrorValue.FileTooLarge && (m_blobStore.FileStreamStore.Partition == byte.MaxValue || m_blobStore.MultiSessionUpdatesSupported))
				{
					error = new Error(ErrorValue.MrtPartitionReachedQuota);
				}
				throw new ErrorException(error, ex);
			}
		}

		public override void Abort()
		{
			Zombie();
		}

		private void Zombie()
		{
			m_blobStore = null;
			m_pendingBlobs = null;
			m_pendingDeletes = null;
			m_deleteAllExistingState = false;
			m_disposalEscrow = null;
		}
	}

	private SPFileStreamStore m_spFileStreamStore;

	private ulong m_bsnLast;

	private ulong m_allocBsnLast;

	private DisposalEscrow m_disposalEscrow;

	private HostBlobStoreMetrics m_metrics;

	private Config m_config;

	public SPFileStreamStore FileStreamStore => m_spFileStreamStore;

	public bool IsContentAllocStore => FileStreamStore.IsContentAllocStore;

	public override bool NewFile => !FileStreamStore.FileExists;

	public override CobaltFilePartition.Schema SourceFileSchema => FileStreamStore.SourceFileSchema;

	public override HostBlobStoreSchema SourceHostBlobStoreSchema => FileStreamStore.SourceHostBlobStoreSchema;

	public override bool SourceCellSchemaIsGenericFda => FileStreamStore.SourceCellSchemaIsGenericFda;

	public override SPFileStreamSchema SourceCellSchema => FileStreamStore.SourceCellSchema;

	public override CobaltFilePartition.Schema TargetFileSchema => FileStreamStore.TargetFileSchema;

	public override int HistoricalVersion => FileStreamStore.HistVersion;

	public override SPFileLevel Level => FileStreamStore.Level;

	public override Guid DocumentId => FileStreamStore.DocId;

	public override ulong CurrentStreamLength => (ulong)FileStreamStore.OldStreamLength;

	public override bool InitedFromNativeCode => FileStreamStore.InitedFromNativeCode;

	public override bool MultiSessionUpdatesSupported
	{
		get
		{
			return m_spFileStreamStore.UseNewMRTStore;
		}
		set
		{
			throw new InvalidOperationException();
		}
	}

	public SPFileStreamHostBlobStore(SPFileStreamStore spFileStreamStore, Config config = null)
	{
		m_spFileStreamStore = spFileStreamStore;
		m_config = config ?? new Config();
		m_metrics = new HostBlobStoreMetrics();
	}

	public SPFileStreamHostBlobStore(SPFileStreamStore spFileStreamStore, DisposalEscrow disposalEscrow, Config config = null)
		: this(spFileStreamStore, config)
	{
		ConfigureDisposal(disposalEscrow);
	}

	public override void ConfigureDisposal(DisposalEscrow disposalEscrow)
	{
		m_disposalEscrow = disposalEscrow;
	}

	public override void ExecuteQuery(IEnumerable<Query> queries)
	{
		ThrowIfDisposalNotConfigured();
		if (queries == null)
		{
			return;
		}
		m_metrics.Roundtrips++;
		m_metrics.Queries++;
		try
		{
			foreach (Query query3 in queries)
			{
				if (!(query3 is ChangesQuery changesQuery))
				{
					continue;
				}
				ulong? quotaInBytes = ((changesQuery.BlobBytesQuota == 0 || changesQuery.BlobBytesQuota == ulong.MaxValue) ? ((ulong?)null) : ((changesQuery.BlobBytesQuota <= int.MaxValue) ? new ulong?(changesQuery.BlobBytesQuota) : new ulong?(ulong.MaxValue)));
				ConvertBlobExclusionToByteTagRange(changesQuery.ExcludeFilter, out var typeGEQFilter, out var typeLEQFilter);
				bool moreBlobs;
				List<Blob> blobsAfterBSN = FileStreamStore.GetBlobsAfterBSN((long)changesQuery.WaterlineBsn, null, doConsistencyCheck: true, out moreBlobs, allowExpiredBlobs: true, quotaInBytes, typeLEQFilter, typeGEQFilter, m_disposalEscrow);
				changesQuery.AreChangesIncomplete = moreBlobs;
				changesQuery.NewWaterlineBsn = changesQuery.WaterlineBsn;
				m_metrics.ChangeQueriedBlobs += blobsAfterBSN.Count;
				foreach (Blob item in blobsAfterBSN)
				{
					if (changesQuery.NewWaterlineBsn < item.Bsn)
					{
						changesQuery.NewWaterlineBsn = item.Bsn;
					}
					m_metrics.ChangeQueriedBlobBytes += (ulong)item.Data.Length;
				}
				if (!moreBlobs && changesQuery.NewWaterlineBsn < (ulong)FileStreamStore.CurrentStoreBSN)
				{
					changesQuery.NewWaterlineBsn = (ulong)FileStreamStore.CurrentStoreBSN;
				}
				if (changesQuery.IncludeMultiSessionUpdateHostBlobs && !changesQuery.AreChangesIncomplete)
				{
					SPFileStreamStore sPFileStreamStore = FileStreamStore.CreateForContentAlloc();
					blobsAfterBSN.AddRange(sPFileStreamStore.GetBlobsAfterBSN((long)changesQuery.WaterlineBsn, null, doConsistencyCheck: true, out moreBlobs, allowExpiredBlobs: true, quotaInBytes, typeLEQFilter, typeGEQFilter, m_disposalEscrow));
					changesQuery.AreChangesIncomplete = moreBlobs;
					changesQuery.NewWaterlineBsn = changesQuery.WaterlineBsn;
					m_metrics.ChangeQueriedBlobs += blobsAfterBSN.Count;
					foreach (Blob item2 in blobsAfterBSN)
					{
						if (changesQuery.NewWaterlineBsn < item2.Bsn)
						{
							changesQuery.NewWaterlineBsn = item2.Bsn;
						}
						m_metrics.ChangeQueriedBlobBytes += (ulong)item2.Data.Length;
					}
					if (!moreBlobs && changesQuery.NewWaterlineBsn < (ulong)sPFileStreamStore.CurrentStoreBSN)
					{
						changesQuery.NewWaterlineBsn = (ulong)sPFileStreamStore.CurrentStoreBSN;
					}
				}
				changesQuery.QueriedBlobs = blobsAfterBSN;
			}
			HashSet<long> hashSet = new HashSet<long>();
			HashSet<long> hashSet2 = new HashSet<long>();
			foreach (BlobQuery item3 in queries.OfType<BlobQuery>())
			{
				if (item3.IncludeMultiSessionUpdateHostBlobs)
				{
					hashSet2.Add((long)item3.HostBlobId);
				}
				else
				{
					hashSet.Add((long)item3.HostBlobId);
				}
			}
			if (hashSet.Count <= 0 && hashSet2.Count <= 0)
			{
				return;
			}
			if (hashSet2.Any())
			{
				SPFileStreamStore sPFileStreamStore2 = FileStreamStore.CreateForContentAlloc();
				List<Blob> blobsById = sPFileStreamStore2.GetBlobsById(hashSet2.ToList(), doConsistencyCheck: true, m_disposalEscrow);
				foreach (BlobQuery query in from q in queries.OfType<BlobQuery>()
					where q.IncludeMultiSessionUpdateHostBlobs
					select q)
				{
					BlobQuery blobQuery = query;
					Predicate<Blob> match = (Blob x) => x.HostBlobId == query.HostBlobId;
					blobQuery.QueriedBlob = blobsById.Find(match);
					if (query.QueriedBlob != null)
					{
						Blob queriedBlob = query.QueriedBlob;
						m_metrics.ReadBlobsFound++;
						m_metrics.ReadBlobBytes += (ulong)queriedBlob.Data.Length;
						m_metrics.EffectiveReadBlobBytes += HostBlobStoreMetricsExt.GetEffectiveSize((ulong)queriedBlob.Data.Length, GetTargetBlobSize(queriedBlob.ChangeFrequency));
					}
					else
					{
						hashSet.Add((long)query.HostBlobId);
					}
				}
			}
			if (hashSet.Count <= 0)
			{
				return;
			}
			List<Blob> blobsById2 = FileStreamStore.GetBlobsById(hashSet.ToList(), doConsistencyCheck: true, m_disposalEscrow);
			foreach (BlobQuery query2 in from q in queries.OfType<BlobQuery>()
				where !q.IncludeMultiSessionUpdateHostBlobs || q.QueriedBlob == null
				select q)
			{
				BlobQuery blobQuery2 = query2;
				Predicate<Blob> match2 = (Blob x) => x.HostBlobId == query2.HostBlobId;
				blobQuery2.QueriedBlob = blobsById2.Find(match2);
				if (query2.QueriedBlob != null)
				{
					Blob queriedBlob2 = query2.QueriedBlob;
					m_metrics.ReadBlobsFound++;
					m_metrics.ReadBlobBytes += (ulong)queriedBlob2.Data.Length;
					m_metrics.EffectiveReadBlobBytes += HostBlobStoreMetricsExt.GetEffectiveSize((ulong)queriedBlob2.Data.Length, GetTargetBlobSize(queriedBlob2.ChangeFrequency));
				}
				else
				{
					m_metrics.ReadBlobsNotFound++;
				}
			}
		}
		catch (Exception ex)
		{
			throw new ErrorException(CobaltCoreHostServices.Instance.MapExceptionToCobaltError(ex), ex);
		}
	}

	public override Update CreateUpdate(StoreBase.StoreUpdateOptions options = null)
	{
		ThrowIfDisposalNotConfigured();
		if (!MultiSessionUpdatesSupported && options != null && options.TransactionContext != TransactionContext.Normal)
		{
			throw new InvalidOperationException("Store does not support multi-session updates.");
		}
		if (options != null && options.TransactionContext == TransactionContext.MultiSession)
		{
			return new UpdateImpl(new SPFileStreamHostBlobStore(FileStreamStore.CreateForContentAlloc(), m_disposalEscrow, m_config), m_disposalEscrow, m_config.AllowInterleavedPuts, options);
		}
		return new UpdateImpl(this, m_disposalEscrow, m_config.AllowInterleavedPuts, options);
	}

	public override ulong GetCurrentStoreBsn(TransactionContext transactionContext)
	{
		ulong num = ((m_bsnLast == 0) ? ((ulong)FileStreamStore.CurrentStoreBSN) : m_bsnLast);
		if (transactionContext == TransactionContext.Normal || IsContentAllocStore)
		{
			return num;
		}
		if (m_allocBsnLast == 0)
		{
			m_allocBsnLast = (ulong)FileStreamStore.ContentAllocBsn;
		}
		m_allocBsnLast = Math.Max(num, m_allocBsnLast);
		return m_allocBsnLast;
	}

	public override HostBlobStoreMetrics GetMetrics()
	{
		return m_metrics;
	}

	public override HostBlobAllocation AllocateBlob(BlobChangeFrequency freq, BlobTag tag, TransactionContext transactionContext)
	{
		HostBlobAllocation hostBlobAllocation = new HostBlobAllocation();
		hostBlobAllocation.BlobId = AllocateBsn(transactionContext);
		hostBlobAllocation.Bsn = AllocateBsn(transactionContext);
		hostBlobAllocation.ChangeFrequency = freq;
		hostBlobAllocation.Tag = tag;
		hostBlobAllocation.TargetSize = (uint)GetTargetBlobSize(freq);
		return hostBlobAllocation;
	}

	public override ulong AllocateBsn(TransactionContext transactionContext)
	{
		if (m_bsnLast == 0)
		{
			m_bsnLast = base.CurrentStoreBsn;
		}
		if (transactionContext == TransactionContext.Normal || IsContentAllocStore)
		{
			return ++m_bsnLast;
		}
		if (m_allocBsnLast == 0)
		{
			m_allocBsnLast = Math.Max((ulong)FileStreamStore.CreateForContentAlloc().CurrentStoreBSN, m_bsnLast);
		}
		return ++m_allocBsnLast;
	}

	public override ulong GetTargetBlobSize(BlobChangeFrequency freq)
	{
		return (ulong)FileStreamStore.TargetBlobSize;
	}

	public override ulong GetStartBsn(TransactionContext transactionContext)
	{
		if (transactionContext != TransactionContext.FinalMultiSession)
		{
			return (ulong)FileStreamStore.CurrentStoreBSN;
		}
		return Math.Max((ulong)FileStreamStore.CreateForContentAlloc().CurrentStoreBSN, (ulong)FileStreamStore.CurrentStoreBSN);
	}

	internal override SPFileStreamType ConvertBlobTagToSPFileStreamType(BlobTag blobTag)
	{
		return m_spFileStreamStore.ConvertBlobTagToSPFileStreamType(blobTag);
	}

	internal override BlobTag ConvertSPFileStreamTypeToBlobTag(SPFileStreamType byteTag)
	{
		return m_spFileStreamStore.ConvertSPFileStreamTypeToBlobTag(byteTag);
	}

	private void ConvertBlobExclusionToByteTagRange(BlobTagExcludeFilter excludeFilter, out SPFileStreamType typeGEQFilter, out SPFileStreamType typeLEQFilter)
	{
		if (m_spFileStreamStore.SourceHostBlobStoreSchema == HostBlobStoreSchema.PreBeta1Tagging)
		{
			switch (excludeFilter)
			{
			case BlobTagExcludeFilter.ExcludeHashedData:
			case BlobTagExcludeFilter.ExcludeLeafOrOdbData:
			case BlobTagExcludeFilter.ExcludeHashedAndLeafOrOdbData:
				typeGEQFilter = SPFileStreamType.NeedForFullFile;
				typeLEQFilter = SPFileStreamType.NeedForFullFile;
				break;
			default:
				typeGEQFilter = SPFileStreamType.NeedForFullFile;
				typeLEQFilter = SPFileStreamType.PreBeta1Max;
				break;
			}
			return;
		}
		switch (excludeFilter)
		{
		default:
			typeGEQFilter = SPFileStreamType.LeafOrOdbData;
			typeLEQFilter = SPFileStreamType.HashedLeafOrOdbData;
			break;
		case BlobTagExcludeFilter.ExcludeHashedData:
			typeGEQFilter = SPFileStreamType.LeafOrOdbData;
			typeLEQFilter = SPFileStreamType.NeedForFullFile2;
			break;
		case BlobTagExcludeFilter.ExcludeLeafOrOdbData:
			typeGEQFilter = SPFileStreamType.NeedForFullFile2;
			typeLEQFilter = SPFileStreamType.HashedData;
			break;
		case BlobTagExcludeFilter.ExcludeHashedAndLeafOrOdbData:
			typeGEQFilter = SPFileStreamType.NeedForFullFile2;
			typeLEQFilter = SPFileStreamType.NeedForFullFile2;
			break;
		}
	}

	private void Zombie()
	{
		m_spFileStreamStore = null;
		m_disposalEscrow = null;
	}

	private void ThrowIfDisposalNotConfigured()
	{
		if (m_disposalEscrow == null)
		{
			throw new InvalidOperationException("Can't use the store without having configured its disposal.");
		}
	}
}
