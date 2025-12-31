using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Specifies the name of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; element to be used when rendering a field on a mobile form. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileListFieldSelector : SPMobileListTemplateSelector
{
	/// <summary>Gets the first part of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; ID that is specified by the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileListFieldSelector" />.</summary>
	/// <returns>A <see cref="T:System.String" /> that specifies the first part of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; ID.</returns>
	public override string DefaultPrefix
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return "MobileCustomListField";
		}
	}

	/// <summary>Gets the type of the field.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the third part of the <see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" /> ID that is specified by the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileListFieldSelector" />. </returns>
	public string FieldType
	{
		get
		{
			if (Field == null)
			{
				return string.Empty;
			}
			return Field.TypeAsString;
		}
	}

	/// <summary>Gets the type of the field.</summary>
	/// <returns>A <see cref="T:System.String" /> that specifies the data type of field as a numeral. </returns>
	public string FieldTypeId
	{
		get
		{
			if (Field == null)
			{
				return string.Empty;
			}
			int type = (int)Field.Type;
			return Convert.ToString(type, CultureInfo.InvariantCulture);
		}
	}

	/// <summary>Gets the internal name of the field.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the fourth part of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; ID that is specified by <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileListFieldSelector" />. </returns>
	public string InternalName
	{
		get
		{
			if (Field == null)
			{
				return string.Empty;
			}
			return Field.InternalName;
		}
	}

	/// <summary>Gets the field &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; to use if the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; specified by the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileListFieldSelector.TemplateName" /> property is not found. </summary>
	/// <returns>A <see cref="T:System.String" /> that specifies the default field &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; ID.</returns>
	public override string DefaultTemplateName => "MobileDefaultListField";

	/// <summary>Gets the name of the preferred &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; that is used for rendering the field. </summary>
	/// <returns>A <see cref="T:System.String" /> that specifies the full ID of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; that is used for rendering the field. </returns>
	public override string TemplateName
	{
		get
		{
			if (!string.IsNullOrEmpty(ListType) && !string.IsNullOrEmpty(FieldType) && !string.IsNullOrEmpty(InternalName))
			{
				string elementSeparator = ElementSeparator;
				string text = DefaultPrefix + elementSeparator + ListType;
				string text2 = DefaultPrefix + elementSeparator + ListTypeId;
				string text3 = text + elementSeparator + FieldType;
				string text4 = text + elementSeparator + FieldTypeId;
				string text5 = text2 + elementSeparator + FieldType;
				string text6 = text2 + elementSeparator + FieldTypeId;
				string text7 = text3 + elementSeparator + InternalName;
				string text8 = text4 + elementSeparator + InternalName;
				string text9 = text5 + elementSeparator + InternalName;
				string text10 = text6 + elementSeparator + InternalName;
				string[] array = new string[10] { text7, text8, text9, text10, text3, text4, text5, text6, text, text2 };
				string[] array2 = array;
				foreach (string text11 in array2)
				{
					if (SPControlTemplateManager.GetTemplateByName(text11) != null)
					{
						return text11;
					}
				}
				return DefaultTemplateName;
			}
			return base.TemplateName;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileListFieldSelector" /> class. </summary>
	public SPMobileListFieldSelector()
	{
	}
}
