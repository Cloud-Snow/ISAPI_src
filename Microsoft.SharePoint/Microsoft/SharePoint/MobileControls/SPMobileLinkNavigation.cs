using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders, on a mobile page, usually in the Footer (Navigation) section, a link control that opens a page. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileLinkNavigation : SPMobileNavigation
{
	private string m_Url = string.Empty;

	internal int WebTitleLimit => SPMobileUtility.GetMobileConfigValueAsInt(Web, "mobile_webtitlelimit");

	public override string Text
	{
		get
		{
			if (AppendWebTitleToText && !string.IsNullOrEmpty(base.Text) && Web != null)
			{
				CultureInfo invariantCulture = CultureInfo.InvariantCulture;
				string format = SPResource.GetString("MobileNavigationTextWithWebTitle");
				string ellipsisString = SPMobileUtility.GetEllipsisString(Web.Title, WebTitleLimit);
				return string.Format(invariantCulture, format, new object[2] { base.Text, ellipsisString });
			}
			return base.Text;
		}
		set
		{
			base.Text = value;
		}
	}

	public virtual bool AppendWebTitleToText { get; set; }

	/// <summary>Gets the file name of the mobile page or form that is opened by the control.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the file name of the page or form.</returns>
	protected virtual string PageFileName => string.Empty;

	/// <summary>Gets or sets the URL of the mobile page or form that is opened by the control. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the page or form.</returns>
	public virtual string Url
	{
		get
		{
			if (string.IsNullOrEmpty(m_Url))
			{
				m_Url = GenerateUrl();
			}
			return m_Url;
		}
		set
		{
			m_Url = value;
		}
	}

	/// <summary>Gets the URL of the content type of the current list item. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the content type of the current list item.</returns>
	protected virtual string ContentTypeUrl => string.Empty;

	/// <summary>Gets the URL of the mobile page or form that is opened by the control. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the page or form.</returns>
	protected virtual string GenerateUrl()
	{
		return string.Empty;
	}

	/// <summary>Creates the child controls of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileLinkNavigation" />.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		MobileControl mobileControl = AddAccessKey(CreateLinkControl());
		if (mobileControl != null)
		{
			Controls.Add(mobileControl);
		}
	}

	/// <summary>Sets the properties of the child Link or Label control. </summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.MobileControl" />, specifically, a <see cref="T:System.Web.UI.MobileControls.Link" /> or a <see cref="T:System.Web.UI.MobileControls.Label" />; that has had its properties set to provide the functionality of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileLinkNavigation" />. </returns>
	protected virtual MobileControl CreateLinkControl()
	{
		MobileControl result = null;
		if (DisplayNavigation && !string.IsNullOrEmpty(Text))
		{
			if (!string.IsNullOrEmpty(Url))
			{
				Link link = new Link();
				link.Text = TextWithAccessKey;
				link.NavigateUrl = Url;
				link.BreakAfter = BreakAfter;
				link.Alignment = Alignment;
				result = link;
			}
			else
			{
				Label label = new Label();
				label.Text = Text;
				label.BreakAfter = BreakAfter;
				result = label;
			}
		}
		return result;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileLinkNavigation" /> class. </summary>
	public SPMobileLinkNavigation()
	{
	}
}
