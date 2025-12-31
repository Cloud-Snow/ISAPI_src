using System;
using System.Security.Permissions;
using System.Web;
using System.Web.Configuration;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a clickable control that performs some action on a mobile page; typically, the action is to open another page. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileNavigation : SPMobileComponent
{
	private string m_Text = string.Empty;

	private string m_AccessKey = string.Empty;

	private string m_AccessKeySymbol = string.Empty;

	/// <summary>Gets or sets the text for the navigation control, either the label on a button or the text of a link.</summary>
	/// <returns>A <see cref="T:System.String" /> object that represents the label of a button or the text of a link.</returns>
	public virtual string Text
	{
		get
		{
			return m_Text;
		}
		set
		{
			m_Text = value;
		}
	}

	/// <summary>Gets an object that has information about the capabilities of the mobile device.</summary>
	/// <returns>An <see cref="T:System.Web.Configuration.HttpCapabilitiesBase" /> object that provides information about the capabilities of the mobile device. </returns>
	protected HttpCapabilitiesBase Capability => Page.Request.Browser;

	/// <summary>Gets or sets the hardware shortcut key that raises the Click event on the navigation control.</summary>
	/// <returns>A <see cref="T:System.String" /> object that represents the name of a physical key on the mobile device.</returns>
	public virtual string AccessKey
	{
		get
		{
			return m_AccessKey;
		}
		set
		{
			m_AccessKey = value;
		}
	}

	/// <summary>Gets or sets a string of one or more characters that identifies the access key (<see cref="P:Microsoft.SharePoint.MobileControls.SPMobileNavigation.AccessKey" />). </summary>
	/// <returns>A <see cref="T:System.String" /> object that represents the symbol for the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileNavigation.AccessKey" />.</returns>
	public virtual string AccessKeySymbol
	{
		get
		{
			if (string.IsNullOrEmpty(m_AccessKeySymbol))
			{
				m_AccessKeySymbol = "[" + AccessKey + "]";
			}
			return m_AccessKeySymbol;
		}
		set
		{
			m_AccessKeySymbol = value;
		}
	}

	/// <summary>Gets the access key together with an identification of the control that it "clicks".</summary>
	/// <returns>A <see cref="T:System.String" /> object that represents the access key and specifies the function it performs when pressed. </returns>
	public virtual string TextWithAccessKey
	{
		get
		{
			if (!string.IsNullOrEmpty(AccessKey) && Capability != null && Capability.SupportsAccesskeyAttribute)
			{
				return AccessKeySymbol + " " + Text;
			}
			return Text;
		}
	}

	/// <summary>Gets a value that indicates whether the control is visible.</summary>
	/// <returns>true if the control is visible; otherwise, false. </returns>
	protected virtual bool DisplayNavigation => true;

	/// <summary>Registers the value of the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileNavigation.AccessKey" /> property as the access key for the specified control. </summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.MobileControl" /> object that is identical to the <paramref name="navigation" /> parameter except that it now has a custom attribute identifying the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileNavigation.AccessKey" /> property as its access key.</returns>
	/// <param name="navigation">A <see cref="T:System.Web.UI.MobileControls.MobileControl" /> object for which the.<see cref="P:Microsoft.SharePoint.MobileControls.SPMobileNavigation.AccessKey" /> property becomes the access key.</param>
	protected virtual MobileControl AddAccessKey(MobileControl navigation)
	{
		if (navigation != null && Capability != null && Capability.SupportsAccesskeyAttribute)
		{
			navigation.CustomAttributes.Add("AccessKey", AccessKey);
		}
		return navigation;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileNavigation" /> class. </summary>
	public SPMobileNavigation()
	{
	}
}
