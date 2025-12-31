using System;
using System.Collections.Generic;
using Cobalt;
using Cobalt.AllMetrics;

namespace Microsoft.SharePoint;

internal abstract class SPHostBlobStore : HostBlobStore, IHostBlobStoreUpdateCallback
{
	public abstract bool NewFile { get; }

	public abstract CobaltFilePartition.Schema SourceFileSchema { get; }

	public abstract HostBlobStoreSchema SourceHostBlobStoreSchema { get; }

	public abstract bool SourceCellSchemaIsGenericFda { get; }

	public abstract SPFileStreamSchema SourceCellSchema { get; }

	public abstract CobaltFilePartition.Schema TargetFileSchema { get; }

	public abstract int HistoricalVersion { get; }

	public abstract SPFileLevel Level { get; }

	public abstract Guid DocumentId { get; }

	public abstract ulong CurrentStreamLength { get; }

	public abstract bool InitedFromNativeCode { get; }

	public override bool MultiSessionUpdatesSupported
	{
		get
		{
			return false;
		}
		set
		{
			throw new InvalidOperationException();
		}
	}

	public abstract void ConfigureDisposal(DisposalEscrow disposalEscrow);

	internal virtual SPFileStreamType ConvertBlobTagToSPFileStreamType(BlobTag blobTag)
	{
		throw new NotImplementedException();
	}

	internal virtual BlobTag ConvertSPFileStreamTypeToBlobTag(SPFileStreamType byteTag)
	{
		throw new NotImplementedException();
	}

	public override void ExecuteQuery(IEnumerable<Query> queries)
	{
		throw new NotImplementedException();
	}

	public override void RefreshCoherentView()
	{
		throw new NotImplementedException();
	}

	public override HostBlobStoreMetrics GetMetrics()
	{
		throw new NotImplementedException();
	}

	public virtual ulong GetTargetBlobSize(BlobChangeFrequency freq)
	{
		throw new NotImplementedException();
	}

	public virtual HostBlobAllocation AllocateBlob(BlobChangeFrequency freq, BlobTag tag, TransactionContext transactionContext)
	{
		throw new NotImplementedException();
	}

	public virtual ulong AllocateBsn(TransactionContext transactionContext)
	{
		throw new NotImplementedException();
	}

	public virtual ulong GetStartBsn(TransactionContext transactionContext)
	{
		throw new NotImplementedException();
	}
}
