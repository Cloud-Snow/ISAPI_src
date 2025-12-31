using System.Collections.Generic;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Set", "FASTSearchMetadataCrawledPropertyMapping")]
internal sealed class SetMetadataCrawledPropertyMappingCommand : SchemaCommandBase
{
	[Parameter(ParameterSetName = "ManagedProperty", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public ManagedProperty ManagedProperty { get; set; }

	[Alias(new string[] { "ManagedPropertyName", "N" })]
	[Parameter(ParameterSetName = "Name", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public string Name { get; set; }

	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public List<CrawledProperty> CrawledPropertyMapping { get; set; }

	protected override void ProcessRecordInternal()
	{
		ManagedProperty managedProperty = base.ParameterSetName switch
		{
			"ManagedProperty" => ManagedProperty, 
			"Name" => base.Schema.AllManagedProperties[Name], 
			_ => throw new AdminException(ErrorCodeRes.InvalidParameterSet), 
		};
		CrawledPropertyMapping crawledPropertyMappings = managedProperty.GetCrawledPropertyMappings();
		crawledPropertyMappings.Clear();
		foreach (CrawledProperty item in CrawledPropertyMapping)
		{
			crawledPropertyMappings.Add(item);
		}
		managedProperty.SetCrawledPropertyMappings(crawledPropertyMappings);
		WriteObject(managedProperty);
	}
}
