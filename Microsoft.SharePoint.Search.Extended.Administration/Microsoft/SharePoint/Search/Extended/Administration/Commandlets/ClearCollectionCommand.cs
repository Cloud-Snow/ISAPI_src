using System;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Content;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

[Cmdlet("Clear", "FASTSearchContentCollection", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
internal sealed class ClearCollectionCommand : ContentCollectionCommandBase
{
	private bool force;

	[Parameter(Mandatory = true, Position = 0)]
	public string Name { get; set; }

	[Parameter]
	public SwitchParameter Force
	{
		get
		{
			return force;
		}
		set
		{
			force = value;
		}
	}

	protected override void ProcessRecordInternal()
	{
		WriteDebug("Process Record in ClearCollection command start");
		base.ProcessRecordInternal();
		ContentCollection contentCollection = base.Collections[Name];
		if (contentCollection != null)
		{
			if ((bool)Force || ShouldProcess($"{Name}"))
			{
				WriteVerbose($"Clearing content collection {Name}, this may take some time");
				base.Collections.ClearCollection(contentCollection);
			}
		}
		else
		{
			WriteError(new ErrorRecord(new ArgumentException("The content collection '" + Name + "' does not exist."), ErrorCodeRes.CollectionDoesNotExistError, ErrorCategory.ObjectNotFound, null));
		}
		WriteDebug("Process Record in ClearCollection command done ");
	}
}
