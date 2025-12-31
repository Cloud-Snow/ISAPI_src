using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the scope to which the feature applies.</summary>
[SubsetCallableType]
public enum SPFeatureScope
{
	/// <summary>Specifies that the scope is not valid.</summary>
	ScopeInvalid = -1,
	/// <summary>Specifies server farm.</summary>
	Farm,
	/// <summary>Specifies Web application.</summary>
	WebApplication,
	/// <summary>Specifies site collection.</summary>
	Site,
	/// <summary>Specifies Web site.</summary>
	Web
}
