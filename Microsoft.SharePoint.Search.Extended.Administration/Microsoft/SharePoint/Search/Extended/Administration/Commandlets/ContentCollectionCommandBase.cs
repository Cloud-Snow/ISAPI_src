using System;
using Microsoft.SharePoint.Search.Extended.Administration.Content;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

internal abstract class ContentCollectionCommandBase : CommandBase, IDisposable
{
	public const string COLLECTION_SUFFIX = "FASTSearchContentCollection";

	public const string PIPELINE_SUFFIX = "FASTSearchDocumentProcessingPipeline";

	public const string GET_COLLECTION_COMMAND = "Get-FASTSearchContentCollection";

	public const string NEW_COLLECTION_COMMAND = "New-FASTSearchContentCollection";

	public const string REMOVE_COLLECTION_COMMAND = "Remove-FASTSearchContentCollection";

	public const string CLEAR_COLLECTION_COMMAND = "Clear-FASTSearchContentCollection";

	public const string GET_PIPELINE_COMMAND = "Get-FASTSearchDocumentProcessingPipeline";

	private static ContentContext privateContext;

	private ContentContext contentContext
	{
		get
		{
			if (privateContext == null)
			{
				privateContext = new ContentContext();
			}
			return privateContext;
		}
	}

	protected ContentCollectionCollection Collections => contentContext.Collections;

	protected PipelineCollection Pipelines => contentContext.Pipelines;

	protected override void BeginProcessingInternal()
	{
		WriteDebug("BeginProcessing on ContentCollection command base");
	}

	protected override void ProcessRecordInternal()
	{
		WriteDebug("Process record on ContentCollection command base");
	}

	protected override void EndProcessingInternal()
	{
		WriteDebug("EndProcessing on ContentCollection command base");
	}

	protected override void StopProcessingInternal()
	{
	}

	private void PerformCleanup()
	{
		if (privateContext != null)
		{
			privateContext.Dispose();
		}
		privateContext = null;
	}

	public new void Dispose()
	{
		base.Dispose();
		GC.SuppressFinalize(this);
	}

	~ContentCollectionCommandBase()
	{
		PerformCleanup();
	}
}
