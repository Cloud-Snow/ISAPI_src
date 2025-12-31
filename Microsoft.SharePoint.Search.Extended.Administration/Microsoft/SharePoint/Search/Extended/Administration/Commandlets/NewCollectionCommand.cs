using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Content;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

[Cmdlet("New", "FASTSearchContentCollection")]
internal sealed class NewCollectionCommand : ContentCollectionCommandBase
{
	[Parameter(Mandatory = true, Position = 0)]
	public string Name { get; set; }

	[Parameter(Mandatory = false, Position = 1)]
	public string Description { get; set; }

	[Parameter(Mandatory = false, Position = 3)]
	public string Pipeline { get; set; }

	protected override void ProcessRecordInternal()
	{
		base.ProcessRecordInternal();
		ContentCollection sendToPipeline = base.Collections.AddCollection(Name, Description, Pipeline);
		WriteObject(sendToPipeline);
	}
}
