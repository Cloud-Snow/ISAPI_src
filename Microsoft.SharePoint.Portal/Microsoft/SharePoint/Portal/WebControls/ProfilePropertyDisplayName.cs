using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>Displays the display name of the specified profile property.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[DefaultProperty("DisplayName")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[ToolboxData("<{0}:ProfilePropertyDisplayName runat=server></{0}:ProfilePropertyDisplayName>")]
public class ProfilePropertyDisplayName : Label
{
	private string m_strPropName;

	/// <summary>Returns the display name of the specified profile property.</summary>
	/// <returns>The display name of the profile property.</returns>
	[Bindable(true)]
	[Category("Appearance")]
	[DefaultValue("")]
	public string DisplayName
	{
		get
		{
			ProfilePropertyLoader profilePropertyLoader = ProfilePropertyLoader.FindLoader(Page);
			try
			{
				return HttpUtility.HtmlEncode(profilePropertyLoader.DisplayName(m_strPropName));
			}
			catch (PropertyNotDefinedException)
			{
				return HttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.UserProfileLoader_Error_PropertyNotFound_Text));
			}
			catch
			{
				return string.Empty;
			}
		}
	}

	/// <summary>Gets or sets the text that will be displayed on the page.</summary>
	/// <returns>A string.</returns>
	public override string Text
	{
		get
		{
			return DisplayName;
		}
		set
		{
		}
	}

	/// <summary>Gets or sets the name of the profile property.</summary>
	public string PropertyName
	{
		get
		{
			return m_strPropName;
		}
		set
		{
			m_strPropName = value;
		}
	}

	public ProfilePropertyDisplayName()
	{
	}
}
