using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Provides an interface through which developers can expose to Windows SharePoint Services a single trace log category to assign to trace log messages for a given application.</summary>
[Obsolete("Use SPDiagnosticsCategory")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IDiagnosticsLevel
{
	/// <summary>Gets the name of the trace log category.</summary>
	/// <returns>Returns a String that represents the name of the trace log category.</returns>
	string Name { get; }

	/// <summary>Gets the ID of the trace log category.</summary>
	/// <returns>A String that represents the ID of the trace log category.</returns>
	string Id { get; }

	/// <summary>Gets or sets the trace severity of the trace log category.</summary>
	/// <returns>Returns a <see cref="T:Microsoft.SharePoint.Administration.TraceSeverity" /> enumeration that represents the event severity of the category.</returns>
	TraceSeverity TraceSeverity { get; set; }

	/// <summary>Gets or sets the event severity of the trace log category.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.Administration.EventSeverity" /> enumeration that represents the event severity of the category.</returns>
	EventSeverity EventSeverity { get; set; }

	/// <summary>Determines whether to hide the trace log category in the Windows SharePoint Services Central Administration user interface.</summary>
	/// <returns>A Boolean value. true to display the trace log category in the Central Administration user interface; false to hide the trace log category.</returns>
	bool Hidden { get; }
}
