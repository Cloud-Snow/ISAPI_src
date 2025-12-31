using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Set", "FASTSearchMetadataFullTextIndex")]
internal sealed class SetMetadataFullTextIndexCommand : SchemaCommandBase
{
	[Parameter(ParameterSetName = "FullTextIndex", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public FullTextIndex FullTextIndex { get; set; }

	[Alias(new string[] { "FullTextIndexName", "N" })]
	[Parameter(ParameterSetName = "Name", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public string Name { get; set; }

	[Parameter(Mandatory = false)]
	[ValidateNotNullOrEmpty]
	public string Description { get; set; }

	[Parameter(Mandatory = false)]
	[ValidateNotNullOrEmpty]
	public bool? StemmingEnabled { get; set; }

	protected override void ProcessRecordInternal()
	{
		FullTextIndex fullTextIndex = base.ParameterSetName switch
		{
			"FullTextIndex" => FullTextIndex, 
			"Name" => base.Schema.AllFullTextIndecies[Name], 
			_ => throw new AdminException(ErrorCodeRes.InvalidParameterSet), 
		};
		if (Description != null)
		{
			fullTextIndex.Description = Description;
		}
		if (StemmingEnabled.HasValue)
		{
			fullTextIndex.StemmingEnabled = StemmingEnabled.Value;
		}
		fullTextIndex.Update();
		WriteObject(fullTextIndex);
	}
}
