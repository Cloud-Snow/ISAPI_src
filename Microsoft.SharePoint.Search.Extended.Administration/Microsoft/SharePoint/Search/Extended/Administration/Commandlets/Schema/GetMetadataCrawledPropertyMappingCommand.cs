using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Get", "FASTSearchMetadataCrawledPropertyMapping")]
internal sealed class GetMetadataCrawledPropertyMappingCommand : SchemaCommandBase
{
	[Parameter(ParameterSetName = "ManagedProperty", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public ManagedProperty ManagedProperty { get; set; }

	[Parameter(ParameterSetName = "Name", Mandatory = true, Position = 0, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public string Name { get; set; }

	protected override void ProcessRecordInternal()
	{
		CrawledPropertyMapping crawledPropertyMappings = (base.ParameterSetName switch
		{
			"ManagedProperty" => ManagedProperty, 
			"Name" => base.Schema.AllManagedProperties[Name], 
			_ => throw new AdminException(ErrorCodeRes.InvalidParameterSet), 
		}).GetCrawledPropertyMappings();
		foreach (CrawledProperty item in crawledPropertyMappings)
		{
			WriteObject(item);
		}
	}
}
