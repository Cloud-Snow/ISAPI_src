using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface SearchSetting : Describable, Identifiable
{
	DateTime? StartDate { get; set; }

	DateTime? EndDate { get; set; }

	Keyword Keyword { get; }

	SearchSettingGroup Group { get; }

	ContextCollection Contexts { get; }

	void AttachContext(Context cx);

	void DetachContext(Context cx);

	void DetachContexts();
}
