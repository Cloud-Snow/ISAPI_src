using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class PersonalWebPartPage : WebPartPage, IPersonalPage
{
	private const string MyDocViewPageName = "MyDocViewPage";

	private PersonalPageCommon m_objCommon;

	private bool m_shouldRegisterProfileHeaderScript;

	public bool IsPersonal => m_objCommon.IsPersonal;

	public SPSite PersonalSite => m_objCommon.PersonalSite;

	public SPWeb PersonalWeb => m_objCommon.PersonalWeb;

	public UserProfile Profile => m_objCommon.Profile;

	public UserProfile MyProfile => m_objCommon.MyProfile;

	public bool IsProfileError => m_objCommon.IsProfileError;

	public string PersonalSiteUrl => m_objCommon.PersonalSiteUrl;

	public string PersonalSiteLayoutsUrl => m_objCommon.PersonalSiteLayoutsUrl;

	public ProfilePropertyLoader ProfilePropertyLoader => m_objCommon.ProfilePropertyLoader;

	public SPSite HostSite => m_objCommon.HostSite;

	public SPWeb HostWeb => m_objCommon.HostWeb;

	public bool ShouldRegisterProfileHeaderScript => m_shouldRegisterProfileHeaderScript;

	public PersonalWebPartPage()
	{
		m_objCommon = new PersonalPageCommon();
	}

	protected override void OnInit(EventArgs e)
	{
		m_objCommon.OnInit(this);
		base.OnInit(e);
		m_shouldRegisterProfileHeaderScript = ShouldRegisterProfileHeaderScriptCheck();
	}

	protected override void OnLoad(EventArgs e)
	{
		using (new SPMonitoredScope("PersonalWebPartPage.OnLoad"))
		{
			if (Profile != null && !Profile.IsPlaceHolder)
			{
				PageUrlNormalization.SetUrl(Profile.PublicUrl);
			}
			base.OnLoad(e);
		}
	}

	protected override void Render(HtmlTextWriter writer)
	{
		base.Render(writer);
		m_objCommon.Dispose();
	}

	protected override void OnUnload(EventArgs e)
	{
		base.OnUnload(e);
		m_objCommon.Dispose();
	}

	protected override void OnPreRender(EventArgs e)
	{
		bool flag = IsMyDocViewPage();
		if (flag)
		{
			MySiteUserControlHelpers.LogMUIUserExperienceInMySites();
		}
		if (ShouldRegisterProfileHeaderScript)
		{
			RegisterProfileHeaderScript(Profile, this);
			if (flag)
			{
				MyDocViewPage_RegisterMySiteDocumentsTitleScript();
			}
		}
		base.OnPreRender(e);
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null)
		{
			current.TrimById("Ribbon.WebPartPage.Manage");
			current.TrimById("Ribbon.WebPartPage.Approval");
			current.TrimById("Ribbon.WebPartPage.Workflow");
			current.TrimById("Ribbon.WebPartInsert.Text");
			current.TrimById("Ribbon.WebPartInsert.Media");
			if (!(Page is MySitePublicWebPartPage))
			{
				current.CommandUIVisible = true;
				current.MakeTabAvailable("Ribbon.Read");
				current.TrimById("Ribbon.WebPartPage.Actions.MakeHomePage");
			}
		}
	}

	private bool IsMyDocViewPage()
	{
		bool result = false;
		string text = Page.ToString();
		if (!string.IsNullOrEmpty(text))
		{
			result = text.IndexOf("MyDocViewPage", StringComparison.OrdinalIgnoreCase) >= 0;
		}
		return result;
	}

	private bool ShouldRegisterProfileHeaderScriptCheck()
	{
		bool result = false;
		if (Profile != null && !Profile.IsSelf && (Profile.IsPlaceHolder || (!MySiteUserControlHelpers.IsPersonPage(Profile, SPAlternateUrl.ContextUri, "Person.aspx") && !MySiteUserControlHelpers.IsPersonPage(Profile, SPAlternateUrl.ContextUri, "PersonImmersive.aspx"))))
		{
			result = !SPRequestParameterUtility.TryGetValue<bool>(Page.Request, "MaintainUserChrome");
		}
		return result;
	}

	internal static void RegisterProfileHeaderScript(UserProfile profile, Page page)
	{
		if (!SPPageContentManager.IsStartupScriptRegistered(page, page.GetType(), "ProfileHeader"))
		{
			ScriptLink.RegisterOnDemand(page, "portal.js", localizable: false);
			ScriptLink.RegisterOnDemand(page, "SP.UI.MySiteCommon.js", localizable: false);
			ScriptLink.RegisterOnDemand(page, "clienttemplates.js", localizable: false);
			string personaJSON = MySiteUserControlHelpers.GetPersonaJSON(profile, "User", ProfilePropertyImage.ProfileImageSize.Medium);
			string text = "\r\n                            var context = new ContextInfo();\r\n                            context.Templates = {};\r\n                            context.ListData = {};\r\n                            context.ListData['UserData'] = " + personaJSON + ";\r\n                            context.ListData['UserDispUrl'] = '" + (profile.IsPlaceHolder ? "" : WCUtil.EcmaText(UserProfileGlobal.GetMySitePortalUrl(profile, UserProfileGlobal.GetProfilePage(), layouts: false))) + "';\r\n                            context.ListData['UserDispParam'] = '" + WCUtil.EcmaText("AccountName") + "';";
			if (!profile.IsPlaceHolder)
			{
				text += "\r\n                            SP.SOD.executeFunc('portal.js', 'MySite_RenderProfileHeader', function () {\r\n                                MySite_RenderProfileHeader(context);});";
			}
			SPPageContentManager.RegisterStartupScript(page, page.GetType(), "ProfileHeader", text);
		}
	}

	private void MyDocViewPage_RegisterMySiteDocumentsTitleScript()
	{
		checked
		{
			if (!SPPageContentManager.IsStartupScriptRegistered(this, GetType(), "MySite_RenderMySiteDocumentsTitleRegistered"))
			{
				string localizedString = SPUtility.GetLocalizedString("$Resources:spscore,DocumentsWeHaveInCommon_Title;", null, (uint)CultureInfo.CurrentUICulture.LCID);
				string text = ((PersonalSite != null) ? PersonalSite.MakeFullUrl("Documents/Forms/SharedWithMe.aspx?DocumentsWeHaveInCommon=true") : "#");
				string empty = string.Empty;
				string text2 = ((Profile != null) ? Profile.DisplayName : string.Empty);
				if (!string.IsNullOrEmpty(text2))
				{
					string localizedString2 = SPUtility.GetLocalizedString("$Resources:spscore,MySiteDocumentsTitle;", null, (uint)CultureInfo.CurrentUICulture.LCID);
					empty = string.Format(CultureInfo.CurrentCulture, localizedString2, new object[1] { text2 });
				}
				else
				{
					empty = SPUtility.GetLocalizedString("$Resources:spscore,PeopleFeatures_MyDocuments_Text;", null, (uint)CultureInfo.CurrentUICulture.LCID);
				}
				string text3 = ((Profile != null) ? UserProfile.GetMySiteDocumentLibraryFullUrl(Profile, defaultView: false) : "#");
				bool flag = false;
				string script = "\r\n                            document['HideMybraryBranding'] = true;\r\n                            if (typeof(document.mySiteDocCtx) == 'undefined' || document.mySiteDocCtx == null)\r\n                            {\r\n                                document.mySiteDocCtx = new ContextInfo();\r\n                            }\r\n                            document.mySiteDocCtx.ctx = context;\r\n                            document.mySiteDocCtx.Templates = {};\r\n                            document.mySiteDocCtx.ListData = {};" + (flag ? "\r\n                            document.mySiteDocCtx.ListData['hideRefLink'] = 'true'" : string.Empty) + "\r\n                            document.mySiteDocCtx.ListData['commonDocTitle'] = '" + WCUtil.EcmaText(localizedString) + "';\r\n                            document.mySiteDocCtx.ListData['commonDocUrl'] = '" + WCUtil.EcmaText(text) + "';\r\n                            document.mySiteDocCtx.ListData['mySiteDocTitle'] = '" + WCUtil.EcmaText(empty) + "';\r\n                            document.mySiteDocCtx.ListData['mySiteDocUrl'] = '" + WCUtil.EcmaText(text3) + "';\r\n                            SP.SOD.executeFunc('portal.js', 'MySite_RenderMySiteDocumentsTitle', function () {\r\n                                MySite_RenderMySiteDocumentsTitle(document.mySiteDocCtx, context);});";
				SPPageContentManager.RegisterStartupScript(this, GetType(), "MySite_RenderMySiteDocumentsTitleRegistered", script);
			}
		}
	}
}
