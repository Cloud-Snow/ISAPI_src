using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Selects, based on the type of the current site, a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template to either render a section (Header, Contents, or Footer) of a mobile home page or redirect the mobile device to a home page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileWebTemplateSelector : SPMobileTemplateSelector
{
	/// <summary>Gets the ID (of a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template) that has, in its second segment, the name of the site definition of the current Web site. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> ID whose second segment consists of the value of the Name attribute of the Collaborative Application Markup Language (CAML)Template element (of the SharePoint WEBTEMP.XML file) for the current type of Web site. For example, the Name value for the blog site definition is "BLOG". </returns>
	public virtual string WebTypeTemplate
	{
		get
		{
			if (Web == null)
			{
				return string.Empty;
			}
			string oldValue = "Default";
			string webTemplate = Web.WebTemplate;
			return DefaultTemplateName.Replace(oldValue, webTemplate);
		}
	}

	/// <summary>Gets the ID (of a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template) that has, in its second segment, the ID number of the site definition of the current Web site. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the ID of a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template that uses, in its second segment, the value of the ID attribute of the Collaborative Application Markup Language (CAML)Template element (of the SharePoint WEBTEMP.XML file) for the current type of Web site. For example, the ID value for the blog site definition is "9". </returns>
	public virtual string WebIdTemplate
	{
		get
		{
			if (Web == null)
			{
				return string.Empty;
			}
			CultureInfo invariantCulture = CultureInfo.InvariantCulture;
			string oldValue = "Default";
			string newValue = Convert.ToString(Web.WebTemplateId, invariantCulture);
			return DefaultTemplateName.Replace(oldValue, newValue);
		}
	}

	/// <summary>Gets the ID of the <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template that is used to render the section of the home page, if it can be found in any .ascx file in C:\\Program Files\Common Files\Microsoft Shared\web server extensions\12\TEMPLATE\CONTROLTEMPLATES. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the ID of a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> template for which <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileWebTemplateSelector" /> looks in C:\\Program Files\Common Files\Microsoft Shared\web server extensions\12\TEMPLATE\CONTROLTEMPLATES. </returns>
	public override string TemplateName
	{
		get
		{
			string result = DefaultTemplateName;
			if (SPMobileUtility.IsValidTemplateName(WebTypeTemplate))
			{
				result = WebTypeTemplate;
			}
			else if (SPMobileUtility.IsValidTemplateName(WebIdTemplate))
			{
				result = WebIdTemplate;
			}
			return result;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileWebTemplateSelector" /> class. </summary>
	public SPMobileWebTemplateSelector()
	{
	}
}
