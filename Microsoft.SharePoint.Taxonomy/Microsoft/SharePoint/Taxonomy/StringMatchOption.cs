using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Taxonomy;

/// <summary>Indicates whether a source string and a target string are an exact match or if they start to match.</summary>
[ClientCallableType(ServerTypeId = "20242A1C-19CC-4125-9618-1F540DAA2057", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
public enum StringMatchOption
{
	/// <summary />
	StartsWith,
	/// <summary />
	ExactMatch
}
