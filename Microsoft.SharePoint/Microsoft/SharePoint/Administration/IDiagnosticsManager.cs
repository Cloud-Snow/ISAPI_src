using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Provides an interface through which developers can expose to Windows SharePoint Services the categories to assign to trace log messages for a given application.</summary>
[Obsolete("Use SPDiagnosticsServiceBase")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IDiagnosticsManager
{
	/// <summary>Gets a collection of all trace log categories for the application.</summary>
	/// <returns>Returns an enumerable collection of <see cref="T:Microsoft.SharePoint.Administration.IDiagnosticsLevel" /> objects.</returns>
	IEnumerable<IDiagnosticsLevel> GetItems();

	/// <summary>Gets the specified trace log category.</summary>
	/// <returns>Returns a <see cref="T:Microsoft.SharePoint.Administration.IDiagnosticsLevel" /> class that represents the trace log category.</returns>
	/// <param name="name">The name of the trace log category to return.</param>
	IDiagnosticsLevel GetItem(string name);

	/// <summary>Resets the specified trace log category to its default event and trace severities.</summary>
	/// <param name="item">The trace log category to reset.</param>
	void ResetItem(IDiagnosticsLevel item);

	/// <summary>Sets all trace log categories defined for the application to the specified event and trace severities.</summary>
	/// <param name="traceSeverity">The trace severity to assign to all the trace log categories defined for the application.</param>
	/// <param name="eventSeverity">The event severity to assign to all the trace log categories defined for the application.</param>
	void SetAll(TraceSeverity traceSeverity, EventSeverity eventSeverity);

	/// <summary>Sets all trace log categories defined for the application to the specified trace severity.</summary>
	/// <param name="traceSeverity">The trace severity to assign to all the trace log categories defined for the application.</param>
	void SetAll(TraceSeverity traceSeverity);

	/// <summary>Resets all trace log categories defined for the application to their default event and trace severities.</summary>
	void ResetAll();

	/// <summary>Updates Windows SharePoint Services with any changes made to the trace log categories.</summary>
	void Update();
}
