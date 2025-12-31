using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Set", "FASTSearchMetadataFullTextIndexMapping")]
internal sealed class SetMetadataFullTextIndexMappingCommand : SchemaCommandBase
{
	[Alias(new string[] { "FullTextIndexMapping", "M" })]
	[Parameter(ParameterSetName = "Mapping", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	[ValidateNotNullOrEmpty]
	public FullTextIndexMapping Mapping { get; set; }

	[Alias(new string[] { "ImportanceLevel", "L" })]
	[Parameter(Mandatory = true)]
	public int Level { get; set; }

	protected override void ProcessRecordInternal()
	{
		ManagedProperty managedProperty = Mapping.ManagedProperty;
		FullTextIndex fullTextIndex = Mapping.FullTextIndex;
		Mapping.Delete();
		FullTextIndexMappingCollection fullTextIndexMappings = managedProperty.GetFullTextIndexMappings();
		FullTextIndexMapping sendToPipeline = fullTextIndexMappings.Create(fullTextIndex, Level);
		WriteObject(sendToPipeline);
	}
}
