using System.Collections.ObjectModel;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>The interface supported by filter providers.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ITransformableFilterValues
{
	/// <summary>Gets a value indicating whether all values are allowed.</summary>
	bool AllowAllValue { get; }

	/// <summary>Gets a value indicating whether empty values are allowed. </summary>
	bool AllowEmptyValue { get; }

	/// <summary>Gets a value indicating whether multiple values are allowed. </summary>
	bool AllowMultipleValues { get; }

	/// <summary>Gets a string representing the parameter name. </summary>
	string ParameterName { get; }

	/// <summary>Gets the parameter values.</summary>
	ReadOnlyCollection<string> ParameterValues { get; }
}
