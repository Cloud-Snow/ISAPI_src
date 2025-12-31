using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Selects, based on the current type of list, a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template to render a list on a mobile page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileListTemplateSelector : SPMobileTemplateSelector
{
	private bool m_WithFolder;

	/// <summary>Gets the name of the type of the current list.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the Name value of the type of the current list. For example, the Name of the Discussions type is "DiscussionBoard". </returns>
	public virtual string ListType
	{
		get
		{
			if (List == null)
			{
				return string.Empty;
			}
			return List.BaseTemplate.ToString();
		}
	}

	/// <summary>Gets the list type ID of the current list.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the Type value of the current list. For example, the Type value for the Contacts list is "105". </returns>
	public virtual string ListTypeId
	{
		get
		{
			if (List == null)
			{
				return string.Empty;
			}
			int baseTemplate = (int)List.BaseTemplate;
			return Convert.ToString(baseTemplate, CultureInfo.InvariantCulture);
		}
	}

	/// <summary>Gets the name of the base list type from which the list type of the current list was derived. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the base type of the current list.</returns>
	public virtual string BaseType
	{
		get
		{
			if (List == null)
			{
				return string.Empty;
			}
			return List.BaseType.ToString();
		}
	}

	/// <summary>Gets the ID number of the base list type from which the list type of the current list was derived. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the ID number of the base type of the current list.</returns>
	public virtual string BaseTypeId
	{
		get
		{
			if (List == null)
			{
				return string.Empty;
			}
			int baseType = (int)List.BaseType;
			return Convert.ToString(baseType, CultureInfo.InvariantCulture);
		}
	}

	/// <summary>Gets or sets a value that indicates whether the current list is a folder within a list. </summary>
	/// <returns>true if the current list is a folder; otherwise, false.</returns>
	public bool WithFolder
	{
		get
		{
			return m_WithFolder;
		}
		set
		{
			m_WithFolder = value;
		}
	}

	/// <summary>Gets the first segment of a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> ID. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the first segment of a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template.</returns>
	public override string DefaultPrefix
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			string text = base.DefaultPrefix;
			if (WithFolder)
			{
				text += "Folder";
			}
			return text;
		}
	}

	/// <summary>Gets the ID (of a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template) that has, in its second segment, the name of the list definition of the current list. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> ID that has the Name value of the current type of list as its second segment. For example, the Name of the Discussions type is "DiscussionBoard". </returns>
	public virtual string ListTypeTemplate
	{
		get
		{
			string oldValue = "Default";
			return DefaultTemplateName.Replace(oldValue, ListType);
		}
	}

	/// <summary>Gets the ID (of a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template) that has, in its second segment, the type ID of the list definition of the current list. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> ID that has the Type value of the current list as its second segment. For example, the Type value for the Contacts list is "105". </returns>
	public virtual string ListTypeIdTemplate
	{
		get
		{
			string oldValue = "Default";
			return DefaultTemplateName.Replace(oldValue, ListTypeId);
		}
	}

	/// <summary>Gets the ID (of a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template) that has, in its second segment, the name of the base list type from which the list type of the current list was derived. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> ID that has the base type name of the current list as its second segment. (Contrast this property with <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileListTemplateSelector.ListTypeTemplate" />.)</returns>
	public virtual string BaseTypeTemplate
	{
		get
		{
			string oldValue = "Default";
			return DefaultTemplateName.Replace(oldValue, BaseType);
		}
	}

	/// <summary>Gets the ID (of a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template) that has, in its second segment, the ID number of the base list type from which the list type of the current list was derived. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> ID that has the base type ID number of the current list as its second segment. (Contrast this property with <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileListTemplateSelector.ListTypeIDTemplate" />.)</returns>
	public virtual string BaseTypeIdTemplate
	{
		get
		{
			string oldValue = "Default";
			return DefaultTemplateName.Replace(oldValue, BaseTypeId);
		}
	}

	/// <summary>Gets the ID of the <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template that is used to render the list, if it can be found in any .ascx file in C:\Program Files\Common Files\Microsoft Shared\web server extensions\12\TEMPLATE\CONTROLTEMPLATES. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the ID of a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template for which <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileListTemplateSelector" /> looks in C:\Program Files\Common Files\Microsoft Shared\web server extensions\12\TEMPLATE\CONTROLTEMPLATES. </returns>
	public override string TemplateName
	{
		get
		{
			string result = DefaultTemplateName;
			if (SPMobileUtility.IsValidTemplateName(ListTypeTemplate))
			{
				result = ListTypeTemplate;
			}
			else if (SPMobileUtility.IsValidTemplateName(ListTypeIdTemplate))
			{
				result = ListTypeIdTemplate;
			}
			else if (SPMobileUtility.IsValidTemplateName(BaseTypeTemplate))
			{
				result = BaseTypeTemplate;
			}
			else if (SPMobileUtility.IsValidTemplateName(BaseTypeIdTemplate))
			{
				result = BaseTypeIdTemplate;
			}
			return result;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileListTemplateSelector" /> class. </summary>
	public SPMobileListTemplateSelector()
	{
	}
}
