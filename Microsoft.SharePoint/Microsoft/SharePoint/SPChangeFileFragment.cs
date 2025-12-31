using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SPChangeFileFragment : SPChange
{
	public Guid WebId => base.InternalWebId;

	public Guid ListId => base.InternalListId;

	public Guid DocId => base.InternalUniqueId;

	internal string ServerRelativeUrl => "/" + base.InternalUrl;

	internal SPChangeFileFragment(SPChangeCollection changes, ArrayList rows, int rowIndex)
		: base(changes, rows, rowIndex)
	{
	}
}
