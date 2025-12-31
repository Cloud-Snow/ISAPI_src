using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("New", "FASTSearchMetadataFullTextIndexMapping")]
internal sealed class NewMetadataFullTextIndexMappingCommand : SchemaCommandBase
{
	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public ManagedProperty ManagedProperty { get; set; }

	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public FullTextIndex FullTextIndex { get; set; }

	[Alias(new string[] { "ImportanceLevel", "L" })]
	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public int Level { get; set; }

	protected override void ProcessRecordInternal()
	{
		ManagedPropertyCollection allManagedProperties = base.Schema.AllManagedProperties;
		_ = allManagedProperties[ManagedProperty.Name];
		FullTextIndexMappingCollection fullTextIndexMappings = ManagedProperty.GetFullTextIndexMappings();
		FullTextIndexMapping sendToPipeline = fullTextIndexMappings.Create(FullTextIndex, Level);
		WriteObject(sendToPipeline);
	}
}
