using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Remove", "FASTSearchMetadataFullTextIndexMapping")]
internal sealed class RemoveMetadataFullTextIndexMappingCommand : SchemaCommandBase
{
	[Alias(new string[] { "FullTextIndexMapping", "M" })]
	[Parameter(ParameterSetName = "Mapping", Mandatory = true, Position = 0, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	[ValidateNotNullOrEmpty]
	public FullTextIndexMapping Mapping { get; set; }

	protected override void ProcessRecordInternal()
	{
		Mapping.Delete();
	}
}
