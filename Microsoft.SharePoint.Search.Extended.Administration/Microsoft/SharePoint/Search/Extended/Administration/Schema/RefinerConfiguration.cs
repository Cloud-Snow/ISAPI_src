using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface RefinerConfiguration
{
	DeepRefinementType RefinementType { get; set; }

	float? Divisor { get; set; }

	int? Intervals { get; set; }

	int? Resolution { get; set; }

	RefinerAlgorithm? Algorithm { get; set; }

	string DefaultValue { get; set; }

	int? CutoffMaxBuckets { get; set; }

	Anchoring? Anchoring { get; set; }
}
