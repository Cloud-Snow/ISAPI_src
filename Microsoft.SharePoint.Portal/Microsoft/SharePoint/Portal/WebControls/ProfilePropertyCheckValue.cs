using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>Displays text conditionally based on whether a profile property is null.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[DefaultProperty("Text")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ProfilePropertyCheckValue : Label, IDesignTimeHtmlProvider
{
	private string m_strPropertyNames;

	/// <summary>Gets or sets the names of the profile properties to check for.</summary>
	/// <returns>The profile property names</returns>
	public string PropertyNames
	{
		get
		{
			return m_strPropertyNames;
		}
		set
		{
			m_strPropertyNames = value;
		}
	}

	/// <summary>Retrieves the HTML markup to display the control and populates the collection with the current control designer regions.</summary>
	string IDesignTimeHtmlProvider.GetDesignTimeHtml()
	{
		string valueToEncode = ((PropertyNames == null) ? string.Empty : PropertyNames);
		return SPHttpUtility.HtmlEncode(valueToEncode);
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		ProfilePropertyLoader profilePropertyLoader = ProfilePropertyLoader.FindLoader(Page);
		UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
		if (profilePropertyLoader != null && profilePropertyLoader.IsError)
		{
			return;
		}
		try
		{
			string[] array = m_strPropertyNames.Split(',');
			string[] array2 = array;
			foreach (string text in array2)
			{
				ProfileValueCollectionBase profileValueCollectionBase = null;
				profileValueCollectionBase = ((profilePropertyLoader == null) ? userProfile[text] : profilePropertyLoader.GetProfileValueCollection(text));
				if (profileValueCollectionBase == null || profileValueCollectionBase.Count == 0)
				{
					Visible = false;
					Text = string.Empty;
					break;
				}
			}
		}
		catch (PropertyIsPrivateException)
		{
			Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.UserProfileLoader_PropertyIsPrivate_Text));
		}
		catch
		{
			Text = string.Empty;
		}
	}

	public ProfilePropertyCheckValue()
	{
	}
}
