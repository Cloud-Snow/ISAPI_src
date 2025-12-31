using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Defines the interface that a list event handler must implement to respond to events within a document library.</summary>
[Obsolete("Use V3 style events")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IListEventSink
{
	/// <summary>Responds to changes that occur to a document in a document library.</summary>
	/// <param name="listEvent">A <see cref="T:Microsoft.SharePoint.SPListEvent" /> object that represents the event.</param>
	void OnEvent(SPListEvent listEvent);
}
