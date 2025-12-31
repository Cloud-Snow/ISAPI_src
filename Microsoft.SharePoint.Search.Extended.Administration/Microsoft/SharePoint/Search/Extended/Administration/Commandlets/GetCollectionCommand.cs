using System;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Content;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

[Cmdlet("Get", "FASTSearchContentCollection")]
internal sealed class GetCollectionCommand : ContentCollectionCommandBase
{
	[Parameter(Mandatory = false, Position = 0)]
	public string Name { get; set; }

	protected override void ProcessRecordInternal()
	{
		base.ProcessRecordInternal();
		if (Name != null)
		{
			ContentCollection contentCollection = base.Collections[Name];
			if (contentCollection != null)
			{
				WriteObject(contentCollection);
			}
			else
			{
				WriteError(new ErrorRecord(new ArgumentException("The content collection '" + Name + "' does not exist."), ErrorCodeRes.CollectionDoesNotExistError, ErrorCategory.ObjectNotFound, null));
			}
		}
		else
		{
			if (base.Collections.Count <= 0)
			{
				return;
			}
			foreach (ContentCollection collection in base.Collections)
			{
				WriteObject(collection);
			}
		}
	}
}
