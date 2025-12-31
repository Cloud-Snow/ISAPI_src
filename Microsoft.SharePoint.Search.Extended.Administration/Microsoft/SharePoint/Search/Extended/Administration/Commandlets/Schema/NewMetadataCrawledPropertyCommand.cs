using System;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("New", "FASTSearchMetadataCrawledProperty")]
internal sealed class NewMetadataCrawledPropertyCommand : SchemaCommandBase
{
	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public string Name { get; set; }

	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public Guid Propset { get; set; }

	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public int VariantType { get; set; }

	protected override void ProcessRecordInternal()
	{
		CategoryCollection allCategories = base.Schema.AllCategories;
		Category category;
		try
		{
			category = allCategories[Propset];
		}
		catch (AdminException)
		{
			throw new AdminException(ErrorCodeRes.InvalidPropsetError, Propset.ToString());
		}
		CrawledProperty sendToPipeline = category.CreateCrawledProperty(Name, Propset, VariantType);
		WriteObject(sendToPipeline);
	}
}
