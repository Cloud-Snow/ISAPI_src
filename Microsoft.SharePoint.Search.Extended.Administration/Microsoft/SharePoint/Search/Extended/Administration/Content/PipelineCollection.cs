using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Content;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface PipelineCollection : ICollection<Pipeline>, IEnumerable<Pipeline>, IEnumerable
{
	Pipeline this[string term] { get; }
}
