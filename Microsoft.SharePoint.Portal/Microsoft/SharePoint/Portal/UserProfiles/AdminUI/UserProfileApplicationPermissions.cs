using System;
using System.Globalization;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.AccessControl;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

public class UserProfileApplicationPermissions : ProfileAdminPage
{
	private const string GrantedAccessKey = "Set-SPProfileServiceApplicationSecurity-UserACL";

	protected AclEditor userProfileServiceApplicationAclEditor;

	protected override void OnInit(EventArgs e)
	{
		((DialogMaster)Page.Master).OkButton.Click += OkButton_Click;
		((DialogMaster)Page.Master).OkButton.Enabled = true;
		base.OnInit(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (ProfileAdminPage.CurrentApplicationProxy == null)
		{
			throw new ArgumentOutOfRangeException("No UserProfileApplicationProxy.");
		}
		if (userProfileServiceApplicationAclEditor == null)
		{
			throw new ArgumentOutOfRangeException("No userProfileServiceApplicationAclEditor.");
		}
		string name = StringResourceManager.GetString(LocStringId.ProfileAdmin_ManageUserPermssions_CreatePersonalSite);
		string name2 = StringResourceManager.GetString(LocStringId.ProfileAdmin_ManageUserPermssions_UsePersonalFeatures);
		string name3 = StringResourceManager.GetString(LocStringId.ProfileAdmin_ManageUserPermssions_SocialData);
		SPAcl<UserProfileApplicationUserRights> userAcl = ProfileAdminPage.CurrentApplicationProxy.GetUserAcl(ProfileAdminPage.CurrentPartitionId);
		SPAclSecurity<UserProfileApplicationUserRights> objectSecurity = new SPAclSecurity<UserProfileApplicationUserRights>(new SPNamedAclRights<UserProfileApplicationUserRights>[3]
		{
			new SPNamedAclRights<UserProfileApplicationUserRights>(name, UserProfileApplicationUserRights.CreatePersonalSite | UserProfileApplicationUserRights.UseMicrobloggingAndFollowing),
			new SPNamedAclRights<UserProfileApplicationUserRights>(name2, UserProfileApplicationUserRights.UsePersonalFeatures),
			new SPNamedAclRights<UserProfileApplicationUserRights>(name3, UserProfileApplicationUserRights.UseSocialFeatures)
		}, userAcl);
		userProfileServiceApplicationAclEditor.ObjectSecurity = objectSecurity;
		userProfileServiceApplicationAclEditor.PeoplePicker.ForceClaims = true;
		userProfileServiceApplicationAclEditor.PeoplePicker.SelectionSet = "User,SecGroup";
		Control master = Page.Master;
		Control control = master.FindControl("PlaceHolderDialogHeaderPageTitle");
		Control control2 = master.FindControl("PlaceHolderDialogHeaderSection");
		Control control3 = control2.FindControl("PlaceHolderDialogDescription");
		if (control != null && control.Controls.Count > 1 && control.Controls[1] is Literal && control.Controls[1] is Literal literal)
		{
			literal.Text = SPEncode.HtmlEncode(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ProfileAdmin_ManageUserPermissions_DialogTitle), new object[1] { ProfileAdminPage.CurrentApplicationProxy.DisplayName }));
		}
		if (control3 != null && control3.Controls.Count > 1 && control3.Controls[1] is Literal && control3.Controls[1] is Literal literal2)
		{
			literal2.Text = SPEncode.HtmlEncode(StringResourceManager.GetString(LocStringId.ProfileAdmin_ManageUserPermissions_DialogDescription));
		}
	}

	protected void OkButton_Click(object sender, EventArgs e)
	{
		if (userProfileServiceApplicationAclEditor == null)
		{
			throw new ArgumentOutOfRangeException("No userProfileServiceApplicationAclEditor.");
		}
		SPUtility.ValidateFormDigest();
		userProfileServiceApplicationAclEditor.Update();
		try
		{
			string mySitePortalUrl = ProfileAdminPage.CurrentApplicationProxy.GetMySitePortalUrl(SPUrlZone.Default, SPServiceContext.Current);
			using SPSite sPSite = new SPSite(mySitePortalUrl);
			if (!sPSite.RootWeb.Properties.ContainsKey("Set-SPProfileServiceApplicationSecurity-UserACL"))
			{
				sPSite.RootWeb.Properties["Set-SPProfileServiceApplicationSecurity-UserACL"] = DateTime.UtcNow.ToString();
				sPSite.RootWeb.Properties.Update();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5309534u, ULSCat.msoulscat_SPS_Administration, ULSTraceLevel.Medium, "UserProfileApplicationPermissions.OkButton_Click: Exception setting Set-SPProfileServiceApplicationSecurity-UserACL: {0}.", ex);
		}
		SPAclSecurity<UserProfileApplicationUserRights> sPAclSecurity = (SPAclSecurity<UserProfileApplicationUserRights>)userProfileServiceApplicationAclEditor.ObjectSecurity;
		if (sPAclSecurity != null)
		{
			SPAcl<UserProfileApplicationUserRights> acl = sPAclSecurity.ToAcl();
			ProfileAdminPage.CurrentApplicationProxy.SetUserAcl(ProfileAdminPage.CurrentPartitionId, acl);
			Page.Response.Clear();
			Page.Response.Write("<script type=\"text/javascript\">window.frameElement.commitPopup();</script>");
			Page.Response.End();
		}
	}

	public UserProfileApplicationPermissions()
	{
	}
}
