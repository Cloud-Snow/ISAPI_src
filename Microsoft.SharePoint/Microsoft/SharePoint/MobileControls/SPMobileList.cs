using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a list on a mobile page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileList : SPMobileComponent
{
	private string m_BaseType = string.Empty;

	private string m_TemplateType = string.Empty;

	/// <summary>Gets or sets the base type of a list.</summary>
	/// <returns>A <see cref="T:System.String" /> that specifies the base type of the list.</returns>
	public string BaseType
	{
		get
		{
			if (string.IsNullOrEmpty(m_BaseType))
			{
				return SPBaseType.UnspecifiedBaseType.ToString();
			}
			return m_BaseType;
		}
		set
		{
			m_BaseType = value;
		}
	}

	/// <summary>Gets or sets the underlying template type for the list.</summary>
	/// <returns>A <see cref="T:System.String" /> that specifies the template type of the list.</returns>
	public string TemplateType
	{
		get
		{
			if (string.IsNullOrEmpty(m_TemplateType))
			{
				return SPListTemplateType.InvalidType.ToString();
			}
			return m_TemplateType;
		}
		set
		{
			m_TemplateType = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileList" /> class. </summary>
	public SPMobileList()
	{
	}
}
