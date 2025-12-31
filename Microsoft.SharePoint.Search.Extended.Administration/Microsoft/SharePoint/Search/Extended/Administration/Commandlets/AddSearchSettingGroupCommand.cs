using System.Management.Automation;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

[Cmdlet("New", "FASTSearchSearchSettingGroup")]
internal sealed class AddSearchSettingGroupCommand : SearchSettingGroupCommandBase
{
	public const string NEW_SEARCH_SETTING_GROUP_COMMAND = "New-FASTSearchSearchSettingGroup";

	[Parameter(Mandatory = true)]
	public string Name { get; set; }

	protected override void ProcessRecordInternal()
	{
		WriteObject(base.keywordContext.SearchSettingGroups.AddSearchSettingGroup(Name));
	}
}
