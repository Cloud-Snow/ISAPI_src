using System;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Represents the various node types in Microsoft SharePoint Foundation.</summary>
[Flags]
public enum NodeTypes
{
	/// <summary>Specifies no node types.</summary>
	None = 0,
	/// <summary>Specifies any type of <see cref="T:Microsoft.SharePoint.SPWeb" /> site.</summary>
	Area = 1,
	/// <summary>Specifies a List item in the Pages list.</summary>
	Page = 2,
	/// <summary>Specifies a Microsoft SharePoint Foundation list (SPList).</summary>
	List = 4,
	/// <summary>Specifies a Microsoft SharePoint Foundation list item (SPListItem).</summary>
	ListItem = 8,
	/// <summary>Specifies a CMS Page Layout.</summary>
	PageLayout = 0x10,
	/// <summary>Specifies a navigation heading.</summary>
	Heading = 0x20,
	/// <summary>Specifies an authored link that references a page.</summary>
	AuthoredLinkToPage = 0x40,
	/// <summary>Specifies an authored link that references a Web site or area.</summary>
	AuthoredLinkToWeb = 0x80,
	/// <summary>Specifies a generic authored link.</summary>
	AuthoredLinkPlain = 0x100,
	/// <summary>Specifies a custom node type that may be useful for extensibility purposes.</summary>
	Custom = 0x200,
	/// <summary />
	Error = 0x400,
	/// <summary>Specifies any type of authored link.</summary>
	AuthoredLink = 0x1C0,
	/// <summary>Specifies a combination of Area, Page, Heading and AuthoredLink. Navigation uses this value to determine which node types to return by default.</summary>
	Default = 0x1E3,
	/// <summary>Specifies all node types, including Area, Page, List, ListItem, PageLayout, Heading, AuthoredLink, and Custom.</summary>
	All = 0x3FF
}
