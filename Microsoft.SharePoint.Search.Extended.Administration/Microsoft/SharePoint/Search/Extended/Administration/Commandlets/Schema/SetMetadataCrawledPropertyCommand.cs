using System;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Set", "FASTSearchMetadataCrawledProperty")]
internal sealed class SetMetadataCrawledPropertyCommand : SchemaCommandBase
{
	[Parameter(Mandatory = false)]
	public int? VariantType;

	[Parameter(Mandatory = false)]
	public bool? IsMappedToContents;

	[Parameter(ParameterSetName = "CrawledProperty", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public CrawledProperty CrawledProperty { get; set; }

	[Alias(new string[] { "CrawledPropertyName", "N" })]
	[Parameter(ParameterSetName = "Name", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public string Name { get; set; }

	[Parameter(Mandatory = false)]
	public Guid Propset { get; set; }

	protected override void ProcessRecordInternal()
	{
		CrawledProperty crawledProperty;
		switch (base.ParameterSetName)
		{
		case "CrawledProperty":
			crawledProperty = CrawledProperty;
			break;
		case "Name":
		{
			if (!VariantType.HasValue)
			{
				throw new AdminException(ErrorCodeRes.MissingCrawledPropertyParameterError);
			}
			Category category;
			try
			{
				category = base.Schema.AllCategories[Propset];
			}
			catch (Exception)
			{
				throw new AdminException(ErrorCodeRes.InvalidPropsetError, Propset.ToString());
			}
			crawledProperty = category.GetCrawledProperty(Propset, Name, VariantType.Value);
			break;
		}
		default:
			throw new AdminException(ErrorCodeRes.InvalidParameterSet);
		}
		if (IsMappedToContents.HasValue)
		{
			crawledProperty.IsMappedToContents = IsMappedToContents.Value;
		}
		crawledProperty.Update();
		WriteObject(crawledProperty);
	}
}
