using System;

namespace Microsoft.SharePoint;

/// <summary>Used to filter SharePoint page metadata, and to appropriately handle command data associated with SharePoint site pages.</summary>
[Flags]
public enum RequestResources
{
	/// <summary>Indicates that a specific SharePoint page contains no metadata related to SharePoint features.</summary>
	None = 0,
	/// <summary>Indicates that a specific SharePoint page contains metadata related to SharePoint user information.</summary>
	UserInfoList = 1,
	/// <summary>Indicates that a specific SharePoint page contains metadata related to SharePoint web features, such as language or culture information.</summary>
	WebProperties = 2,
	/// <summary>Indicates that a specific SharePoint page contains metadata related to SharePoint features.</summary>
	Features = 4,
	/// <summary>Indicates that a specific SharePoint page contains metadata related to SharePoint navigation information.</summary>
	NavigationStructure = 8,
	RelatedFields = 0x10,
	List = 0x20
}
