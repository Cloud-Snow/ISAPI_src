using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a clickable control, usually in the Footer (Navigation) section of a mobile page, that performs a function and causes a postback. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileButtonNavigation : SPMobileNavigation
{
	private CommandFormat m_buttonFormat;

	private Command commandControl;

	/// <summary>Gets or sets the URL of the page that opens following the postback caused by the control.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the page that opens when the function of the control is completed. </returns>
	public virtual string RedirectUrl { get; set; }

	/// <summary>Gets a value that indicates whether the navigation control should be visible.</summary>
	/// <returns>true if the control is visible; otherwise, false. </returns>
	protected override bool DisplayNavigation
	{
		get
		{
			bool result = true;
			switch (PageType)
			{
			case PAGETYPE.PAGE_NEWFORM:
				if (!AllowNew(List))
				{
					result = false;
				}
				break;
			case PAGETYPE.PAGE_EDITFORM:
				if (!AllowEdit(ListItem))
				{
					result = false;
				}
				break;
			case PAGETYPE.PAGE_EDITFORMDIALOG:
				if (!AllowDelete(ListItem))
				{
					result = false;
				}
				break;
			}
			return result;
		}
	}

	/// <summary>Gets or sets a value that determines whether the control is a link or a button.</summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.CommandFormat" /> value that indicates whether the control is a button or a link. </returns>
	public virtual CommandFormat ButtonFormat
	{
		get
		{
			return m_buttonFormat;
		}
		set
		{
			m_buttonFormat = value;
		}
	}

	/// <summary>Gets the child <see cref="T:System.Web.UI.MobileControls.Command" /> control that actually does the work of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileButtonNavigation" /> object. </summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.Command" /> that can invoke events.</returns>
	public virtual Command CommandControl
	{
		get
		{
			if (commandControl == null)
			{
				commandControl = new Command();
			}
			return commandControl;
		}
	}

	/// <summary>Creates the child controls of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileButtonNavigation" />.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		MobileControl mobileControl = AddAccessKey(CreateButtonControl());
		if (mobileControl != null)
		{
			Controls.Add(mobileControl);
		}
	}

	/// <summary>Sets the properties of the child <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileButtonNavigation.CommandControl" />. </summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.MobileControl" /> (specifically, a <see cref="T:System.Web.UI.MobileControls.Command" />) that has its properties set to provide the functionality of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileButtonNavigation" /> object. </returns>
	protected virtual MobileControl CreateButtonControl()
	{
		MobileControl result = null;
		if (DisplayNavigation && !string.IsNullOrEmpty(Text))
		{
			CommandControl.Text = TextWithAccessKey;
			CommandControl.Format = ButtonFormat;
			CommandControl.Click += OnClick;
			CommandControl.BreakAfter = BreakAfter;
			result = CommandControl;
		}
		return result;
	}

	/// <summary>Opens the page at <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileButtonNavigation.RedirectUrl" />. </summary>
	[Obsolete("Use SPMobileUtility.Redirect instead.")]
	protected virtual void Redirect()
	{
		if (!string.IsNullOrEmpty(RedirectUrl) && base.Capability != null)
		{
			string key = "requires303Redirect";
			string value = base.Capability[key];
			bool result = false;
			if (bool.TryParse(value, out result) && result)
			{
				int statusCode = 303;
				string statusDescription = "See Other";
				Context.Response.Clear();
				Context.Response.StatusCode = statusCode;
				Context.Response.StatusDescription = statusDescription;
				Context.Response.RedirectLocation = RedirectUrl;
				Context.Response.End();
			}
			else
			{
				SPUtility.Redirect(RedirectUrl, SPRedirectFlags.DoNotEncodeUrl, Context);
			}
		}
	}

	/// <summary>Represents the method that handles the Click event. </summary>
	/// <param name="sender">The source of the event.</param>
	/// <param name="e">An <see cref="T:System.EventArgs" /> that contains the event data. </param>
	protected virtual void OnClick(object sender, EventArgs e)
	{
		SPMobileUtility.Redirect(RedirectUrl, SPRedirectFlags.DoNotEncodeUrl, Context);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileButtonNavigation" /> class. </summary>
	public SPMobileButtonNavigation()
	{
	}
}
