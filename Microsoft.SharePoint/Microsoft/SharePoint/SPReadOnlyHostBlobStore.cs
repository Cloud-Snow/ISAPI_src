using System;
using System.Collections.Generic;
using Cobalt;
using Cobalt.AllMetrics;
using Microsoft.SharePoint.Library;

namespace Microsoft.SharePoint;

internal class SPReadOnlyHostBlobStore : SPHostBlobStore
{
	private HostBlobStore m_hostBlobStore;

	private SPFileInfo m_fileInfo;

	private bool m_initedFromNativeCode;

	public override bool NewFile => m_fileInfo.fileExists == 0;

	public override CobaltFilePartition.Schema SourceFileSchema => ((SPFileStreamSchema)m_fileInfo.streamSchema).GetCobaltFileSchema();

	public override HostBlobStoreSchema SourceHostBlobStoreSchema => ((SPFileStreamSchema)m_fileInfo.streamSchema).GetHostBlobStoreSchema();

	public override bool SourceCellSchemaIsGenericFda => ((SPFileStreamSchema)m_fileInfo.streamSchema).GetCellSchemaIsGenericFda();

	public override SPFileStreamSchema SourceCellSchema => ((SPFileStreamSchema)m_fileInfo.streamSchema).GetCellSchema();

	public override CobaltFilePartition.Schema TargetFileSchema => IntegrationUtils.GetTargetFileSchema();

	public override int HistoricalVersion => m_fileInfo.histVersion;

	public override SPFileLevel Level => (SPFileLevel)m_fileInfo.level;

	public override Guid DocumentId => m_fileInfo.docId;

	public override ulong CurrentStreamLength => (ulong)m_fileInfo.oldStreamLen;

	public override bool InitedFromNativeCode => m_initedFromNativeCode;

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

	public SPReadOnlyHostBlobStore(HostBlobStore hostBlobStore, SPFileInfo fileInfo, bool initedFromNativeCode)
	{
		m_hostBlobStore = hostBlobStore;
		m_fileInfo = fileInfo;
		m_initedFromNativeCode = initedFromNativeCode;
	}

	public override void ConfigureDisposal(DisposalEscrow disposalEscrow)
	{
		throw new NotImplementedException();
	}

	public override void ExecuteQuery(IEnumerable<Query> queries)
	{
		m_hostBlobStore.ExecuteQuery(queries);
	}

	public override Update CreateUpdate(StoreBase.StoreUpdateOptions options = null)
	{
		throw new NotImplementedException();
	}

	public override void RefreshCoherentView()
	{
		m_hostBlobStore.RefreshCoherentView();
	}

	public override HostBlobStoreMetrics GetMetrics()
	{
		return m_hostBlobStore.GetMetrics();
	}

	public override ulong GetCurrentStoreBsn(TransactionContext transactionContext = TransactionContext.Normal)
	{
		if (transactionContext != TransactionContext.Normal)
		{
			throw new NotSupportedException("SPReadOnlyHostBlobStore does not support updates persisting across runtime sessions.");
		}
		return m_hostBlobStore.CurrentStoreBsn;
	}
}
