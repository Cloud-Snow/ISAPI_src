using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Selects, based on current context information such as type of site and type of list, a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template to render part of a mobile page. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileTemplateSelector : SPMobileComponent
{
	private string m_ElementSeparator = "_";

	private string m_Prefix = string.Empty;

	private string m_Suffix = string.Empty;

	/// <summary>Gets or sets the characters that separate the various parts of segmented IDs of <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> templates. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the characters that separate the prefix, suffix, and other parts of a segmented <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> ID. </returns>
	public virtual string ElementSeparator
	{
		get
		{
			return m_ElementSeparator;
		}
		set
		{
			m_ElementSeparator = value;
		}
	}

	/// <summary>Gets the default first part of a segmented ID of a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the default first segment of a segmented <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> ID. </returns>
	public virtual string DefaultPrefix => "Mobile";

	/// <summary>Gets the first part of a segmented ID of a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the first segment of a segmented <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> ID. </returns>
	public virtual string Prefix
	{
		get
		{
			if (string.IsNullOrEmpty(m_Prefix))
			{
				m_Prefix = DefaultPrefix;
			}
			return m_Prefix;
		}
		set
		{
			m_Prefix = value;
		}
	}

	/// <summary>Gets or sets the last part of a segmented ID of a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template and may itself be segmented into parts. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the last segment of a segmented <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> ID. </returns>
	public virtual string Suffix
	{
		get
		{
			if (string.IsNullOrEmpty(m_Suffix) && base.Form is SPMobileForm sPMobileForm)
			{
				m_Suffix = sPMobileForm.PageType.ToString();
			}
			return m_Suffix;
		}
		set
		{
			m_Suffix = value;
		}
	}

	/// <summary>Gets the ID of the <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template that is used if the <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template identified by <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileComponent.TemplateName" /> cannot be found in any .ascx file in C:\Program Files\Common Files\Microsoft Shared\web server extensions\12\TEMPLATE\CONTROLTEMPLATES. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the ID of a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template.</returns>
	public override string DefaultTemplateName => Prefix + ElementSeparator + "Default" + ElementSeparator + Suffix;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileTemplateSelector" /> class. </summary>
	public SPMobileTemplateSelector()
	{
	}
}
