using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Linguistics;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface TermEntityExtractorCollection : LinguisticsCollection<TermEntityExtractor>, ICollection<TermEntityExtractor>, IEnumerable<TermEntityExtractor>, IEnumerable
{
}
