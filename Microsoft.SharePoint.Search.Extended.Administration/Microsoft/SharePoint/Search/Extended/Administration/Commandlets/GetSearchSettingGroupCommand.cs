using System;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

[Cmdlet("Get", "FASTSearchSearchSettingGroup")]
internal sealed class GetSearchSettingGroupCommand : SearchSettingGroupCommandBase
{
	public const string GET_SEARCH_SETTING_GROUP_COMMAND = "Get-FASTSearchSearchSettingGroup";

	[Parameter(Mandatory = false)]
	public string Name { get; set; }

	protected override void ProcessRecordInternal()
	{
		if (Name != null)
		{
			SearchSettingGroup searchSettingGroup = base.keywordContext.SearchSettingGroups[Name];
			if (searchSettingGroup != null)
			{
				WriteObject(searchSettingGroup);
			}
			else
			{
				WriteError(new ErrorRecord(new ArgumentException("The search setting group '" + Name + "' does not exist."), ErrorCodeRes.SearchSettingGroupDoesNotExistError, ErrorCategory.ObjectNotFound, null));
			}
			return;
		}
		if (base.keywordContext.SearchSettingGroups.Count > 0)
		{
			foreach (SearchSettingGroup searchSettingGroup2 in base.keywordContext.SearchSettingGroups)
			{
				WriteObject(searchSettingGroup2);
			}
			return;
		}
		WriteError(new ErrorRecord(new ArgumentException("There exists no search setting groups."), ErrorCodeRes.SearchSettingGroupDoesNotExistError, ErrorCategory.ObjectNotFound, null));
	}
}
