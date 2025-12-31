using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the EnterFolderButton component.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class EnterFolderButton : FormButton
{
	private string m_command = "Ribbon.ListForm.Display.Manage.EnterFolder";

	/// <summary>Gets or sets a Boolean flag that indicates if the button is visible.</summary>
	/// <returns>true if the button is visible; otherwise, false.</returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (ControlMode == SPControlMode.New || ControlMode == SPControlMode.Invalid)
			{
				return false;
			}
			if (base.ListItem == null || base.ListItem.FileSystemObjectType != SPFileSystemObjectType.Folder)
			{
				return false;
			}
			return base.Visible;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			base.Visible = value;
		}
	}

	/// <summary>Gets the button ID.</summary>
	/// <returns>A string that contains the button ID.</returns>
	public override string ButtonID
	{
		get
		{
			if (base.ButtonID == null)
			{
				return "diidIOEnterFolder";
			}
			return base.ButtonID;
		}
	}

	[Category("Behavior")]
	[DefaultValue("")]
	public override string RibbonCommand => m_command;

	/// <summary>Handles the load event of an EnterFolderButton object.</summary>
	/// <param name="e">An EventArgs object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (Visible)
		{
			if (string.IsNullOrEmpty(base.Text))
			{
				base.Text = SPHttpUtility.NoEncode(SPResource.GetString("ButtonTextEnterFolder"));
			}
			if (string.IsNullOrEmpty(AccessKey))
			{
				AccessKey = "+";
			}
			if (string.IsNullOrEmpty(base.NavigateUrl))
			{
				base.NavigateUrl = (string)base.ListItem["FileRef"];
			}
			if (SPRequestParameterUtility.HasParameter(Context.Request, "IsDlg"))
			{
				base.OnClientClick = "window.frameElement.navigateParent(\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(base.NavigateUrl) + "\"); return false;";
			}
		}
	}

	/// <summary>Initializes a new instance of the EnterFolderButton object.</summary>
	public EnterFolderButton()
	{
	}
}
