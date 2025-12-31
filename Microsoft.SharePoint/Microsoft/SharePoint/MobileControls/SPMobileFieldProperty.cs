using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a property of a field in a mobile context. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileFieldProperty : SPMobileFieldMetaData
{
	private string m_PropertyName = string.Empty;

	/// <summary>Gets a string that can be used to look up (in the mobile web.config file) the mobile rendering limit of the field. </summary>
	/// <returns>A <see cref="T:System.String" /> object that represents the lookup key that is used to look up the rendering limit of the field. </returns>
	protected override string TextLengthLimitKey => "mobile_fieldtitlelimit";

	/// <summary>Gets a value that indicates whether the string representation of the value of the field property exceeds the mobile rendering limit. </summary>
	/// <returns>true if the limit is exceeded; otherwise, false. </returns>
	protected override bool IsEllipsisRenderingText
	{
		get
		{
			string property = Field.GetProperty(PropertyName);
			return !string.IsNullOrEmpty(property) && TextLengthLimit > 0 && property.Length > TextLengthLimit;
		}
	}

	/// <summary>Gets or sets the name of the property.</summary>
	/// <returns>A <see cref="T:System.String" /> object that represents the name of the property. </returns>
	public string PropertyName
	{
		get
		{
			return m_PropertyName;
		}
		set
		{
			m_PropertyName = value;
		}
	}

	/// <summary>Gets the display name for the property, possibly truncated.</summary>
	/// <returns>A <see cref="T:System.String" /> object that represents the name of the field property in the UI. </returns>
	public override string DisplayName
	{
		get
		{
			if (Field == null || string.IsNullOrEmpty(PropertyName))
			{
				return string.Empty;
			}
			string text = Field.GetProperty(PropertyName);
			if (NeedEllipsisRendering)
			{
				text = GetEllipsisString(text);
			}
			return text;
		}
	}

	/// <summary>Creates a child <see cref="T:System.Web.UI.MobileControls.LiteralText" /> that renders the property value on the page.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		LiteralText literalText = new LiteralText();
		literalText.Text = DisplayName;
		literalText.BreakAfter = BreakAfter;
		Controls.Add(literalText);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileFieldProperty" /> class. </summary>
	public SPMobileFieldProperty()
	{
	}
}
