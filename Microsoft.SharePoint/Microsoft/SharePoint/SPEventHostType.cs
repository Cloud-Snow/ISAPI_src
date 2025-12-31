using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the type of object that is hosting the event.</summary>
[SubsetCallableType]
public enum SPEventHostType
{
	/// <summary>Not used.</summary>
	Invalid = -1,
	/// <summary>Specifies site collection.</summary>
	Site,
	/// <summary>Specifies site.</summary>
	Web,
	/// <summary>Specifies list.</summary>
	List,
	/// <summary>Specifies list item.</summary>
	ListItem,
	/// <summary>Specifies content type.</summary>
	ContentType,
	/// <summary>Specifies workflow.</summary>
	Workflow,
	/// <summary>Specifies Feature.</summary>
	Feature,
	WorkflowList
}
