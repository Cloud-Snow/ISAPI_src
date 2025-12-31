using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Set", "FASTSearchMetadataCategory")]
internal sealed class SetMetadataCategoryCommand : SchemaCommandBase
{
	[Parameter(Mandatory = false)]
	[ValidateNotNullOrEmpty]
	public bool? MapToContents;

	[Parameter(Mandatory = false)]
	[ValidateNotNullOrEmpty]
	public bool? DiscoverNewProperties;

	[Parameter(Mandatory = false)]
	[ValidateNotNullOrEmpty]
	public string NewName;

	[Parameter(ParameterSetName = "Category", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public Category Category { get; set; }

	[Alias(new string[] { "CategoryName", "N" })]
	[Parameter(ParameterSetName = "Name", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public string Name { get; set; }

	protected override void ProcessRecordInternal()
	{
		Category category = base.ParameterSetName switch
		{
			"Category" => Category, 
			"Name" => base.Schema.AllCategories[Name], 
			_ => throw new AdminException(ErrorCodeRes.InvalidParameterSet), 
		};
		if (DiscoverNewProperties.HasValue)
		{
			category.DiscoverNewProperties = DiscoverNewProperties.Value;
		}
		if (MapToContents.HasValue)
		{
			category.MapToContents = MapToContents.Value;
		}
		if (NewName != null)
		{
			category.Name = NewName;
		}
		category.Update();
		WriteObject(category);
	}
}
