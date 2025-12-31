using System;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

[Cmdlet("Remove", "FASTSearchSearchSettingGroup", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
internal sealed class RemoveSearchSettingGroupCommand : SearchSettingGroupCommandBase
{
	public const string REMOVE_SEARCH_SETTING_GROUP_COMMAND = "Remove-FASTSearchSearchSettingGroup";

	private bool force;

	[Parameter(Mandatory = true)]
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
		SearchSettingGroup searchSettingGroup = base.keywordContext.SearchSettingGroups[Name];
		if (searchSettingGroup != null)
		{
			if ((bool)Force || ShouldProcess($"{Name}"))
			{
				base.keywordContext.SearchSettingGroups.RemoveSearchSettingGroup(Name);
				WriteVerbose(string.Format("Removed search setting group '{0}", Name + "'"));
			}
		}
		else
		{
			WriteError(new ErrorRecord(new ArgumentException(string.Format("Search setting group '" + Name + "' does not exist")), ErrorCodeRes.SearchSettingGroupDoesNotExistError, ErrorCategory.ObjectNotFound, null));
		}
	}
}
