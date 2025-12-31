using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Portal.UserProfiles.AdminUI;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.Audience.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class MemberList : ProfileAdminPage
{
	private const string m_csAudienceGuid = "AudienceGuid";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected TextBoxLoc txtStartsWith;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected DropDownListLoc listSearchBy;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ButtonLoc btnFind;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected LabelLoc lblLastCompDate;

	protected LabelLoc lblChgCount;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Member_List MemberList1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected string PageLevelErrorText = string.Empty;

	private string m_sAudienceGuid;

	private string strQS_Page;

	private string strQS_FindText;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public MemberList()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		try
		{
			base.OnInit(e);
			MemberList1.TxtStartsWith = txtStartsWith;
			MemberList1.ListSearchBy = listSearchBy;
			InitializeComponent();
			if (!Page.IsPostBack)
			{
				listSearchBy.Items.Clear();
				listSearchBy.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.UserProfileManage_AccountName_Text), "AccountName"));
				listSearchBy.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.UserProfileManage_PreferredName_Text), "PreferredName"));
				listSearchBy.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.UserProfileManage_Email_Text), "Email"));
				listSearchBy.SelectedValue = "AccountName";
			}
		}
		catch (Microsoft.SharePoint.Portal.WebControls.UIException ex)
		{
			PageLevelErrorText = ex.Message;
		}
		catch (Exception ex2)
		{
			PageLevelErrorText = StringResourceManager.GetString(LocStringId.AudienceAdmin_Error_General_Text);
			ULS.SendTraceTag(929593445u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AudienceMemberListUI.OnInit(): {0}.", ex2);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		try
		{
			if (!base.IsPostBack)
			{
				FillData();
			}
		}
		catch (Microsoft.SharePoint.Portal.WebControls.UIException ex)
		{
			PageLevelErrorText = ex.Message;
		}
		catch (AudienceArgumentException)
		{
			PageLevelErrorText = StringResourceManager.GetString(LocStringId.AudienceNewEdit_Error_NotExist);
		}
		catch (Exception ex3)
		{
			PageLevelErrorText = StringResourceManager.GetString(LocStringId.AudienceAdmin_Error_General_Text);
			ULS.SendTraceTag(929593446u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AudienceMemberListUI.OnLoad(): {0}.", ex3);
		}
	}

	private void InitializeComponent()
	{
		strQS_Page = SPRequestParameterUtility.GetValue<string>(base.Request, "Page");
		strQS_Page = ((strQS_Page == null) ? string.Empty : strQS_Page);
		strQS_FindText = SPRequestParameterUtility.GetValue<string>(base.Request, "FindText");
		strQS_FindText = ((strQS_FindText == null) ? string.Empty : strQS_FindText);
		m_sAudienceGuid = SPRequestParameterUtility.GetValueCheckType<Guid>(base.Request, "AudienceGuid");
		lblChgCount.Text = StringResourceManager.GetString(LocStringId.AudienceNewEdit_MembersCount_Text);
		lblLastCompDate.Text = StringResourceManager.GetString(LocStringId.AudienceNewEdit_LastComp_Text);
		if (m_sAudienceGuid == null || m_sAudienceGuid.Trim().Length == 0)
		{
			throw new Microsoft.SharePoint.Portal.WebControls.UIException(StringResourceManager.GetString(LocStringId.AudienceRuleList_Error_NoGuid));
		}
		txtStartsWith.Text = string.Empty;
		btnFind.Attributes.Add("onClick", "javascript:" + SPHttpUtility.NoEncode("RestartNumberingAndSubmit") + "();");
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		if (PageLevelErrorText.Length > 0)
		{
			PageLevelError1.ErrorText = PageLevelErrorText;
		}
		base.OnPreRender(e);
	}

	private void FillData()
	{
		AudienceManager currentAudienceManager = ProfileAdminPage.CurrentAudienceManager;
		AudienceCollection audiences = currentAudienceManager.Audiences;
		Microsoft.Office.Server.Audience.Audience audienceByGUIDString = Utilities.GetAudienceByGUIDString(audiences, m_sAudienceGuid);
		SiteContext currentSiteContext = ProfileAdminPage.CurrentSiteContext;
		if (audienceByGUIDString.LastCompilation != new DateTime(1, 1, 1))
		{
			SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
			lblLastCompDate.Text = SPUtility.FormatDate(contextWeb, audienceByGUIDString.LastCompilation, SPDateFormat.DateTime);
		}
		try
		{
			lblChgCount.Text = AdminUIGlobal.ToStringWithNumberFormat(audienceByGUIDString.MemberShipCount, currentSiteContext, 0);
		}
		catch (AudienceInCompilationException)
		{
			lblChgCount.TextLocId = LocStringId.AudienceNewEdit_MembersCount_Compiling_Text;
			PageLevelErrorText = StringResourceManager.GetString(LocStringId.AudienceMemb_MemberCount_Compiling_Error_Text);
			MemberList1.Visible = false;
		}
		PageTitle1.EncodedText += SPHttpUtility.HtmlEncode(audienceByGUIDString.AudienceName);
		PageHeader1.EncodedText += SPHttpUtility.HtmlEncode(audienceByGUIDString.AudienceName);
	}
}
