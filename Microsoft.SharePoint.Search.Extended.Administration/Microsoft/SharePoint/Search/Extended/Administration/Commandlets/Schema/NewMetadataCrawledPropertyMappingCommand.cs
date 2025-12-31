using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("New", "FASTSearchMetadataCrawledPropertyMapping")]
internal sealed class NewMetadataCrawledPropertyMappingCommand : SchemaCommandBase
{
	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public ManagedProperty ManagedProperty { get; set; }

	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public CrawledProperty CrawledProperty { get; set; }

	protected override void ProcessRecordInternal()
	{
		CrawledPropertyMapping crawledPropertyMappings = ManagedProperty.GetCrawledPropertyMappings();
		if (crawledPropertyMappings.Contains(CrawledProperty))
		{
			throw new AdminException(ErrorCodeRes.CrawledPropertyMappingAlreadyExistError);
		}
		crawledPropertyMappings.Add(CrawledProperty);
		ManagedProperty.SetCrawledPropertyMappings(crawledPropertyMappings);
	}
}
