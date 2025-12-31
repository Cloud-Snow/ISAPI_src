using System;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("New", "FASTSearchMetadataCategory")]
internal sealed class NewMetadataCategoryCommand : SchemaCommandBase
{
	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public string Name { get; set; }

	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public Guid Propset { get; set; }

	protected override void ProcessRecordInternal()
	{
		CategoryCollection allCategories = base.Schema.AllCategories;
		Category sendToPipeline = allCategories.Create(Name, Propset);
		WriteObject(sendToPipeline);
	}
}
