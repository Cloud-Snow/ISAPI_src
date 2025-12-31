using System.IO;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

[Cmdlet("Get", "FASTSearchResource")]
internal sealed class GetResourceCommand : ResourceStoreCommandBase
{
	[Parameter(Mandatory = true, Position = 1)]
	public string FilePath { get; set; }

	protected override void ProcessRecordInternal()
	{
		ResourceStore resourceStore = base.rsContext.ResourceStore;
		using Stream stream = resourceStore.Download(base.Path);
		byte[] array = new byte[4096];
		using FileStream fileStream = new FileStream(FilePath, FileMode.Create, FileAccess.Write);
		int num = 0;
		while ((num = stream.Read(array, 0, array.Length)) != 0)
		{
			fileStream.Write(array, 0, num);
			fileStream.Flush();
		}
	}
}
