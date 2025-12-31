using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Content;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ContentCollectionCollection : ICollection<ContentCollection>, IEnumerable<ContentCollection>, IEnumerable
{
	ContentCollection this[string name] { get; }

	ContentCollection AddCollection(string name, string description, Pipeline pipeline);

	ContentCollection AddCollection(string name, string description);

	void ModifyCollection(ContentCollection collection);

	void ClearCollection(ContentCollection collection);

	ContentCollection AddCollection(string name, string description, string pipeline);
}
