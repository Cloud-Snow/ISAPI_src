using System.Management.Automation;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

[Cmdlet("Remove", "FASTSearchResource")]
internal sealed class RemoveResourceCommand : ResourceStoreCommandBase
{
	protected override void ProcessRecordInternal()
	{
		base.rsContext.ResourceStore.Delete(base.Path);
	}
}
