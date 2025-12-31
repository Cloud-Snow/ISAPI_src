using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Defines event receivers for events associated with SharePoint objects (such as Web sites, lists, documents, content types, or specific SharePoint features.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISPEventReceiversHost
{
	/// <summary>Gets the globally-unique identifier (GUID) for a predefined event receiver process which is associated with a particular SharePoint object.</summary>
	/// <returns>A System.Guid that identifies a predefined event receiver.</returns>
	Guid GetReceiverHostId { get; }

	/// <summary>Gets the collection of predefined event receiver processes associated with SharePoint objects.</summary>
	/// <param name="count">A 32-bit integer that defines the maximum number of predefined event receivers.           </param>
	/// <param name="variantEventReceivers">A collection of available event receiver objects.</param>
	void FetchEventReceivers(out int count, out object variantEventReceivers);

	/// <summary>Adds one web-based RPC context process to the collection of all predefined event receiver processes available to the SharePoint server.</summary>
	/// <param name="eventReceiverDefinition">An SPEventReceiverDefinition object that represents the event receiver.</param>
	/// <param name="contextList">An SPList object that represents the the receiver process.</param>
	void AddEventReceiverCallback(SPEventReceiverDefinition eventReceiverDefinition, SPList contextList);

	/// <summary>Gets a collection of predefined event receiver processes which must be triggered as a result of actions associated with particular SharePoint objects. This collection may be composed of any combination of the following: Web sites, lists, documents, content types, or specific SharePoint features.</summary>
	void DirtyEventReceivers();
}
