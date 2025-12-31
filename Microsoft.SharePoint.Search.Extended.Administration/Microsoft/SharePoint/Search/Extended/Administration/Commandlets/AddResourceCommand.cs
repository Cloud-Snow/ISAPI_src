using System.IO;
using System.Management.Automation;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

[Cmdlet("Add", "FASTSearchResource")]
internal sealed class AddResourceCommand : ResourceStoreCommandBase
{
	[Parameter(Mandatory = true, Position = 1)]
	public string FilePath { get; set; }

	protected override void ProcessRecordInternal()
	{
		using FileStream resource = new FileStream(FilePath, FileMode.Open, FileAccess.Read);
		WriteVerbose("Uploading " + FilePath);
		base.rsContext.ResourceStore.Upload(base.Path, resource);
		WriteVerbose("Uploaded " + FilePath);
	}
}
