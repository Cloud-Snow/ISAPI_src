using System;
using System.Collections;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PeopleEditorToolPart : ToolPart
{
	private PeopleEditor m_peopleEditor;

	public override void ApplyChanges()
	{
		EnsureChildControls();
		if (base.ParentToolPane.SelectedWebPart is ContactFieldControl contactFieldControl)
		{
			m_peopleEditor.Validate();
			ArrayList accounts = m_peopleEditor.Accounts;
			if (accounts != null && accounts.Count > 0)
			{
				EnsurePrincipal((string)accounts[0]);
				contactFieldControl.ContactLoginName = (string)accounts[0];
			}
			else
			{
				contactFieldControl.Contact = -1;
				contactFieldControl.ContactLoginName = null;
			}
		}
		base.ApplyChanges();
	}

	protected void EnsurePrincipal(string name)
	{
		if (string.IsNullOrEmpty(name))
		{
			return;
		}
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		SPPrincipal sPPrincipal = null;
		try
		{
			sPPrincipal = contextWeb.SiteUsers[name];
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929593970u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ContactFieldControl.EnsurePrincipal: Selected principal '{0}' was not found in the user collection: '{1}'.", name, ex);
		}
		if (sPPrincipal == null)
		{
			try
			{
				sPPrincipal = contextWeb.SiteGroups[name];
			}
			catch (SPException ex2)
			{
				ULS.SendTraceTag(929593971u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ContactFieldControl.EnsurePrincipal: Selected principal '{0}' was not found in the groups collection: '{1}'.", name, ex2);
			}
		}
		if (sPPrincipal != null)
		{
			return;
		}
		try
		{
			UserProfile userProfile = null;
			if (SPServiceContext.Current != null && UserProfileApplicationProxy.IsAvailable(SPServiceContext.Current))
			{
				try
				{
					UserProfileManager userProfileManager = ProfileLoader.GetProfileLoader().GetUserProfileManager();
					userProfile = ((!userProfileManager.UserExists(name)) ? userProfileManager.CreateUserProfile(name) : userProfileManager.GetUserProfile(name));
				}
				catch (UnauthorizedAccessException)
				{
				}
			}
			if (userProfile != null)
			{
				contextWeb.SiteUsers.Add((string)userProfile["AccountName"].Value, (string)userProfile["WorkEmail"].Value, (string)userProfile["PreferredName"].Value, null);
			}
			else
			{
				contextWeb.SiteUsers.Add(name, null, null, null);
			}
		}
		catch (UserProfileException ex4)
		{
			ULS.SendTraceTag(929593972u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ContactFieldControl.EnsurePrincipal: Selected principal '{0}' user profile error retrieving or creating user profile: '{1}'.", name, ex4);
		}
		catch (SPException ex5)
		{
			ULS.SendTraceTag(929593973u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ContactFieldControl.EnsurePrincipal: Selected principal '{0}' user profile error retrieving or creating SharePoint user: '{1}'.", name, ex5);
		}
	}

	protected override void CreateChildControls()
	{
		Title = StringResourceManager.GetString(LocStringId.ContactDetailsPicker_ToolPane_Title);
		Controls.Add(new LiteralControl("<div class='UserSectionHead'>" + SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.WebPart_ContactField_Account)) + "<br></div>"));
		m_peopleEditor = new PeopleEditor();
		m_peopleEditor.ID = "peopleEditor";
		m_peopleEditor.Width = Unit.Pixel(230);
		m_peopleEditor.MultiSelect = false;
		m_peopleEditor.SelectionSet = "User,SPGroup";
		m_peopleEditor.PlaceButtonsUnderEntityEditor = true;
		Controls.Add(m_peopleEditor);
		base.CreateChildControls();
	}

	protected override void OnPreRender(EventArgs e)
	{
		EnsureChildControls();
		if (ViewState["__PeopleEditorToolPart_Initialized"] != null)
		{
			return;
		}
		if (base.ParentToolPane.SelectedWebPart is ContactFieldControl contactFieldControl)
		{
			SPListItem listItemForOneContact = ContactFieldControl.GetListItemForOneContact(contactFieldControl.Contact, contactFieldControl.ContactLoginName, null);
			if (listItemForOneContact != null)
			{
				m_peopleEditor.CommaSeparatedAccounts = (string)listItemForOneContact["Name"];
			}
		}
		ViewState["__PeopleEditorToolPart_Initialized"] = true;
	}

	protected override void RenderToolPart(HtmlTextWriter output)
	{
		EnsureChildControls();
		base.RenderToolPart(output);
	}
}
