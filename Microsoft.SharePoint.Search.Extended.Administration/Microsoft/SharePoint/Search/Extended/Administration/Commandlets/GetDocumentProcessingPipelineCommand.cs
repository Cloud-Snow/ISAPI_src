using System;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Content;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

[Cmdlet("Get", "FASTSearchDocumentProcessingPipeline")]
internal sealed class GetDocumentProcessingPipelineCommand : ContentCollectionCommandBase
{
	[Parameter(Mandatory = false, Position = 0)]
	public string Name { get; set; }

	protected override void ProcessRecordInternal()
	{
		base.ProcessRecordInternal();
		if (Name != null)
		{
			Pipeline pipeline = base.Pipelines[Name];
			if (pipeline != null)
			{
				WriteObject(pipeline);
			}
			else
			{
				WriteError(new ErrorRecord(new ArgumentException("The document processing pipeline '" + Name + "' does not exist."), ErrorCodeRes.InvalidDocumentProcessingPipelineName, ErrorCategory.ObjectNotFound, null));
			}
			return;
		}
		if (base.Pipelines.Count > 0)
		{
			foreach (Pipeline pipeline2 in base.Pipelines)
			{
				WriteObject(pipeline2);
			}
			return;
		}
		WriteError(new ErrorRecord(new ArgumentException("There are no document processing pipelines."), ErrorCodeRes.InvalidDocumentProcessingPipelineName, ErrorCategory.ObjectNotFound, null));
	}
}
