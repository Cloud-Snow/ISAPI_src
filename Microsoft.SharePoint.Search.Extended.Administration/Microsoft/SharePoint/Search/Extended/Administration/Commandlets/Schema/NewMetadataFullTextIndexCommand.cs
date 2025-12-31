using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("New", "FASTSearchMetadataFullTextIndex")]
internal sealed class NewMetadataFullTextIndexCommand : SchemaCommandBase
{
	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public string Name { get; set; }

	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public string Description { get; set; }

	protected override void ProcessRecordInternal()
	{
		FullTextIndexCollection allFullTextIndecies = base.Schema.AllFullTextIndecies;
		FullTextIndex sendToPipeline = allFullTextIndecies.Create(Name, Description);
		WriteObject(sendToPipeline);
	}
}
