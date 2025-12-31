using System;
using System.Security.Permissions;
using System.Web;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Derived from Object.Attribute and used for specifying how a property should be localized.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AttributeUsage(AttributeTargets.Property | AttributeTargets.Field)]
public sealed class ResourcesAttribute : Attribute
{
	/// <summary>Represents the value returned if the <see cref="T:Microsoft.SharePoint.WebPartPages.ResourcesAttribute" /> class is not defined.</summary>
	public const string Undefined = "";

	private string name;

	private string cat;

	private string desc;

	/// <summary>Gets or sets the resource ID that identifies the name of a property when displayed in the <see cref="T:Microsoft.SharePoint.WebPartPages.CustomPropertyToolPart" /> tool part.</summary>
	/// <returns>A string that specifies a resource ID that will be recovered through the LoadResource method.</returns>
	public string Name
	{
		get
		{
			return name;
		}
		set
		{
			name = value;
		}
	}

	/// <summary>Gets or sets the resource ID that identifies the category of a property when displayed in the <see cref="T:Microsoft.SharePoint.WebPartPages.CustomPropertyToolPart" /> tool part.</summary>
	/// <returns>A string that specifies a resource ID that will be recovered through the LoadResource method.</returns>
	public string Category
	{
		get
		{
			return cat;
		}
		set
		{
			cat = value;
		}
	}

	/// <summary>Gets or sets the resource ID that provides a description of a property when it is displayed in the <see cref="T:Microsoft.SharePoint.WebPartPages.CustomPropertyToolPart" /> tool part.</summary>
	/// <returns>A string that specifies a resource ID that will be recovered through the LoadResource method.</returns>
	public string Description
	{
		get
		{
			return desc;
		}
		set
		{
			desc = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.ResourcesAttribute" /> class.</summary>
	/// <param name="propName">The name of a property when displayed in a <see cref="T:Microsoft.SharePoint.WebPartPages.CustomPropertyToolPart" />.</param>
	/// <param name="category">The category of a property when displayed in a <see cref="T:Microsoft.SharePoint.WebPartPages.CustomPropertyToolPart" />.</param>
	/// <param name="description">A description of a property when displayed in a <see cref="T:Microsoft.SharePoint.WebPartPages.CustomPropertyToolPart" />.</param>
	public ResourcesAttribute(string propName, string category, string description)
	{
		name = propName;
		cat = category;
		desc = description;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.ResourcesAttribute" /> class.</summary>
	public ResourcesAttribute()
		: this("", "", "")
	{
	}
}
