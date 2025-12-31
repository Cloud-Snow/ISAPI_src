using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the WorkflowsButton component.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class WorkflowsButton : FormButton
{
	private string m_command = "Ribbon.ListForm.Display.Manage.Workflows";

	/// <summary>Gets or sets a value that indicates whether the button is visible on the current form. </summary>
	/// <returns>true if the button is visible on the current form; otherwise, false. </returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			try
			{
				if (base.ListItem.ContentTypeId.IsChildOf(SPBuiltInContentTypeId.WorkflowTask))
				{
					return false;
				}
			}
			catch
			{
			}
			if (base.List.HasExternalDataSource)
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

	[Category("Behavior")]
	[DefaultValue("")]
	public override string RibbonCommand => m_command;

	/// <summary>Handles the Load event.</summary>
	/// <param name="e">An EventArgs that contains the event data. 
	/// </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (Visible)
		{
			if (string.IsNullOrEmpty(base.Text))
			{
				base.Text = SPHttpUtility.NoEncode(SPResource.GetString("ButtonTextStartWorkflow"));
			}
			if (string.IsNullOrEmpty(base.ImageUrl))
			{
				if (SPUtility.ContextCompatibilityLevel >= 15)
				{
					base.ImageUrl = SPHttpUtility.NoEncode("/" + SPUtility.ContextLayoutsFolder + "/images/workflows.png");
				}
				else
				{
					base.ImageUrl = SPHttpUtility.NoEncode("/" + SPUtility.ContextLayoutsFolder + "/images/workflows.gif");
				}
			}
			if (string.IsNullOrEmpty(AccessKey))
			{
				AccessKey = SPResource.GetString("ButtonTextStartWorkflowAK");
			}
			if (string.IsNullOrEmpty(base.NavigateUrl))
			{
				string keyOrValueToEncode = Convert.ToString(base.ItemId, CultureInfo.InvariantCulture);
				base.NavigateUrl = base.Web.GetServerRelativeUrlFromUrl(SPUtility.ContextLayoutsFolder + "/Workflow.aspx?ID=") + SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode) + "&List=" + base.List.ID.ToString() + "&Source=" + SPHttpUtility.UrlKeyValueEncode(SPHttpUtility.UrlPathEncode(RedirectUrl, allowHashParameter: true));
			}
		}
		base.PermissionContext = PermissionContext.CurrentItem;
		base.PermissionMode = PermissionMode.Any;
		if (base.Permissions == SPBasePermissions.EmptyMask)
		{
			base.Permissions = SPBasePermissions.EditListItems;
		}
	}

	/// <summary>Initializes a new instance of the WorkflowsButton class.</summary>
	public WorkflowsButton()
	{
	}
}
