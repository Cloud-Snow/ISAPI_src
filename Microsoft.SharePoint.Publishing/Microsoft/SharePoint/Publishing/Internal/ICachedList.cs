using System;

namespace Microsoft.SharePoint.Publishing.Internal;

internal interface ICachedList : ICachedObject, IDisposable, ICacheAble
{
	Guid ListID { get; }

	string DefaultViewUrl { get; }

	int WorkflowAssociationsCount { get; }

	bool EnableFolderCreation { get; }

	SPBaseType BaseType { get; }

	SPListTemplateType ListTemplateType { get; }

	string RootFolderUrl { get; }

	string DisplayFormUrl { get; }

	string EditFormUrl { get; }

	string NewFormUrl { get; }

	bool AllowDeletion { get; }

	bool RecordsUseListSetting { get; }

	bool RecordsAllowManualDeclareSetting { get; }

	string GetQueryForView(Guid guid);

	string GetMetadataNavSettingsXml();
}
