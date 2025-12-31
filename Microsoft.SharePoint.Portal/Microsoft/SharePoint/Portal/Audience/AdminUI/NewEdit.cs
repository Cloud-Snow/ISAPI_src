using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.UserProfiles.AdminUI;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Portal.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.Audience.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class NewEdit : ProfileAdminPage
{
	private const int m_ciMaxNameLength = 50;

	private const int m_ciMaxDescLength = 250;

	private const string csEditMode = "Edit";

	private const string csReferrer = "Referrer";

	private const string csGuid = "Guid";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputForm InputForm1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtName;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtDescription;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PeopleEditor OwnerValue;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormRadioButtonList rbtAllAnyRules;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormButtonAtBottom btnOK;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormButtonAtBottom btnCancel;

	private string strQS_Page;

	private string strQS_FindText;

	private bool m_bEdit
	{
		get
		{
			return (bool)ViewState["Edit"];
		}
		set
		{
			ViewState["Edit"] = value;
		}
	}

	private string m_strReferrer
	{
		get
		{
			return (string)ViewState["Referrer"];
		}
		set
		{
			ViewState["Referrer"] = value;
		}
	}

	private string m_sAudienceGuid
	{
		get
		{
			return (string)ViewState["Guid"];
		}
		set
		{
			ViewState["Guid"] = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public NewEdit()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		try
		{
			InitializeComponent();
			base.OnInit(e);
		}
		catch (Exception ex)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.AudienceAdmin_Error_General_Text;
			ULS.SendTraceTag(929593447u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AudienceNewEditUI.OnInit(): {0}.", ex);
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
				if (m_strReferrer == null || m_strReferrer.Length == 0)
				{
					string urlReferer = PageInfo.GetUrlReferer();
					if (urlReferer != null && urlReferer.Length > 0)
					{
						m_strReferrer = urlReferer;
					}
					else
					{
						m_strReferrer = null;
					}
				}
				if (m_bEdit)
				{
					FillData();
				}
				else
				{
					PageHeader1.LocId = LocStringId.AudienceNewEdit_PageTitleNew_Text;
					PageTitle1.LocId = LocStringId.AudienceNewEdit_PageTitleNew_Text;
					InputForm1.DescriptionLocId = LocStringId.AudienceNewEdit_PageSubtitleNew_Text;
				}
			}
			btnCancel.CausesValidation = false;
			if (SPContext.Current.Site.WebApplication.IsAdministrationWebApplication)
			{
				OwnerValue.ForceClaims = true;
			}
		}
		catch (Microsoft.SharePoint.Portal.WebControls.UIException ex)
		{
			PageLevelError1.ErrorText = ex.Message;
		}
		catch (AudienceArgumentException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.AudienceNewEdit_Error_NotExist;
		}
		catch (Exception ex3)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.AudienceAdmin_Error_General_Text;
			ULS.SendTraceTag(929593448u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AudienceNewEditUI.OnLoad(): {0}.", ex3);
		}
	}

	private void InitializeComponent()
	{
		strQS_Page = SPRequestParameterUtility.GetValue<string>(base.Request, "Page");
		strQS_Page = ((strQS_Page == null) ? string.Empty : strQS_Page);
		strQS_FindText = SPRequestParameterUtility.GetValue<string>(base.Request, "FindText");
		strQS_FindText = ((strQS_FindText == null) ? string.Empty : strQS_FindText);
		m_sAudienceGuid = SPRequestParameterUtility.GetValueCheckType<Guid>(base.Request, "AudienceGUID");
		m_bEdit = m_sAudienceGuid != null;
		txtName.Text = "";
		txtDescription.Text = "";
		rbtAllAnyRules.SelectedIndex = 0;
		rbtAllAnyRules.Items[0].Text = StringResourceManager.GetString(LocStringId.AudienceNewEdit_MemberRadioBtnOpt1_Text);
		rbtAllAnyRules.Items[1].Text = StringResourceManager.GetString(LocStringId.AudienceNewEdit_MemberRadioBtnOpt2_Text);
		btnOK.Click += ButtonOK_Click;
		btnCancel.Click += ButtonCancel_Click;
	}

	private void ButtonOK_Click(object sender, EventArgs e)
	{
		try
		{
			if (Page.IsValid)
			{
				Save();
				if (!m_bEdit)
				{
					AudienceManager currentAudienceManager = ProfileAdminPage.CurrentAudienceManager;
					AudienceCollection audiences = currentAudienceManager.Audiences;
					Microsoft.Office.Server.Audience.Audience audience = audiences[txtName.Text];
					m_sAudienceGuid = audience.AudienceID.ToString();
					string strFileName = ProfileAdminPage.AppendApplicationIdToUri(HttpEncodingUtility.UrlPathEncode("Audience_DefRuleEdit.aspx") + "?" + SPHttpUtility.UrlKeyValueEncode("AudienceGUID", m_sAudienceGuid) + "&" + SPHttpUtility.UrlKeyValueEncode("Page", strQS_Page) + "&" + SPHttpUtility.UrlKeyValueEncode("FindText", strQS_FindText));
					AdminUIGlobal.Redirect(this, strFileName);
				}
				ButtonCancel_Click(sender, e);
			}
			else
			{
				PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_GeneralInputError_Text;
			}
		}
		catch (Microsoft.SharePoint.Portal.WebControls.UIException ex)
		{
			PageLevelError1.ErrorText = ex.Message;
		}
		catch (AudienceArgumentException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.AudienceNewEdit_Error_NotExist;
		}
		catch (AudienceDuplicateNameException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.AudienceNewEdit_Error_NameAlreadyExists;
		}
		catch (AudienceInCompilationException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.AudienceNewEdit_Compiling_Error_Text;
		}
		catch (Exception ex5)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.AudienceAdmin_Error_General_Text;
			ULS.SendTraceTag(929593449u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AudienceNewEditUI.ButtonCancel_Click(): {0}.", ex5);
		}
	}

	private void ButtonCancel_Click(object sender, EventArgs e)
	{
		try
		{
			if (!string.IsNullOrEmpty(m_sAudienceGuid))
			{
				string strFileName = ProfileAdminPage.AppendApplicationIdToUri(HttpEncodingUtility.UrlPathEncode("Audience_View.aspx") + "?" + SPHttpUtility.UrlKeyValueEncode("AudienceGUID", m_sAudienceGuid) + "&" + SPHttpUtility.UrlKeyValueEncode("Page", strQS_Page) + "&" + SPHttpUtility.UrlKeyValueEncode("FindText", strQS_FindText));
				AdminUIGlobal.Redirect(this, strFileName);
			}
			else
			{
				string strFileName2 = ProfileAdminPage.AppendApplicationIdToUri(HttpEncodingUtility.UrlPathEncode("Audience_List.aspx") + "?" + SPHttpUtility.UrlKeyValueEncode("GoToECBGuid", m_sAudienceGuid) + "&" + SPHttpUtility.UrlKeyValueEncode("Page", strQS_Page) + "&" + SPHttpUtility.UrlKeyValueEncode("FindText", strQS_FindText));
				AdminUIGlobal.Redirect(this, strFileName2);
			}
		}
		catch (Exception ex)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.AudienceAdmin_Error_General_Text;
			ULS.SendTraceTag(929593450u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AudienceNewEditUI.ButtonCancel_Click(): {0}.", ex);
		}
	}

	private void FillData()
	{
		AudienceManager currentAudienceManager = ProfileAdminPage.CurrentAudienceManager;
		AudienceCollection audiences = currentAudienceManager.Audiences;
		Microsoft.Office.Server.Audience.Audience audienceByGUIDString = Utilities.GetAudienceByGUIDString(audiences, m_sAudienceGuid);
		PageTitle1.EncodedText += SPHttpUtility.HtmlEncode(audienceByGUIDString.AudienceName);
		PageHeader1.EncodedText += SPHttpUtility.HtmlEncode(audienceByGUIDString.AudienceName);
		AudienceUIGlobal.CheckIsEditable(audienceByGUIDString, PageLevelError1, btnOK);
		if (audienceByGUIDString.GroupOperation == AudienceGroupOperation.AUDIENCE_AND_OPERATION)
		{
			rbtAllAnyRules.SelectedIndex = 0;
		}
		else
		{
			rbtAllAnyRules.SelectedIndex = 1;
		}
		txtName.Text = audienceByGUIDString.AudienceName;
		txtDescription.Text = audienceByGUIDString.AudienceDescription;
		OwnerValue.CommaSeparatedAccounts = audienceByGUIDString.OwnerAccountName;
	}

	private void Save()
	{
		SPUtility.ValidateFormDigest();
		AudienceManager currentAudienceManager = ProfileAdminPage.CurrentAudienceManager;
		AudienceCollection audiences = currentAudienceManager.Audiences;
		Microsoft.Office.Server.Audience.Audience audience = null;
		string text = txtName.Text;
		if (!m_bEdit && audiences.AudienceExist(txtName.Text))
		{
			throw new Microsoft.SharePoint.Portal.WebControls.UIException(StringResourceManager.GetString(LocStringId.AudienceNewEdit_Error_NameAlreadyExists));
		}
		if (m_bEdit)
		{
			audience = Utilities.GetAudienceByGUIDString(audiences, m_sAudienceGuid);
			if (text.Length > 50)
			{
				text = text.Substring(0, 50);
			}
			audience.AudienceName = text;
			string text2 = txtDescription.Text;
			if (text2.Length > 250)
			{
				text2 = text2.Substring(0, 250);
			}
			audience.AudienceDescription = text2;
		}
		else
		{
			audience = audiences.Create(text, txtDescription.Text);
		}
		if (rbtAllAnyRules.SelectedIndex == 0)
		{
			audience.GroupOperation = AudienceGroupOperation.AUDIENCE_AND_OPERATION;
		}
		else
		{
			audience.GroupOperation = AudienceGroupOperation.AUDIENCE_OR_OPERATION;
		}
		OwnerValue.Validate();
		if (OwnerValue.Entities.Count == 0)
		{
			audience.OwnerAccountName = string.Empty;
		}
		else
		{
			audience.OwnerAccountName = ((PickerEntity)OwnerValue.Entities[0]).Key;
		}
		audience.Commit();
	}
}
