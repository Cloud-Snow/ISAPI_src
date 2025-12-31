using System;
using System.Security.Permissions;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Portal.UserProfiles.AdminUI;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.Audience.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class List : ProfileAdminPage
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected LabelLoc lblTotalAudiencesCount;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected LabelLoc lblChangedTotal;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected LabelLoc lblFind;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ToolBarButton btnNew;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ToolBarButton btnDelete;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected TextBoxLoc txtFind;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ButtonLoc btnFind;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Audience_List AudienceList1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public List()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		try
		{
			AudienceList1.TxtStartsWith = txtFind;
			InitializeComponent();
			base.OnInit(e);
		}
		catch (Exception ex)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.AudienceAdmin_Error_General_Text;
			ULS.SendTraceTag(929593441u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AudienceListUI.OnInit(): {0}.", ex);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		try
		{
			int? value = SPRequestParameterUtility.GetValue<int?>(base.Request, "ConsoleView");
			if (value.HasValue)
			{
				AudienceList1.audienceSearchScope = (AudienceSearchScope)value.Value;
			}
			FillData();
			if (AudienceList1.ErrorText != null)
			{
				PageLevelError1.ErrorText = AudienceList1.ErrorText;
			}
		}
		catch (Exception ex)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.AudienceAdmin_Error_General_Text;
			ULS.SendTraceTag(929593442u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AudienceListUI.OnLoad(): {0}.", ex);
		}
	}

	private void InitializeComponent()
	{
		lblTotalAudiencesCount.Text = "";
		lblChangedTotal.Text = "";
		txtFind.Text = "";
		txtFind.ToolTip = StringResourceManager.GetString(LocStringId.AudienceList_FindAudiences_Text);
		btnFind.Attributes.Add("onClick", "javascript:" + SPHttpUtility.NoEncode("RestartNumberingAndSubmit") + "();");
	}

	private void FillData()
	{
		AudienceManager currentAudienceManager = ProfileAdminPage.CurrentAudienceManager;
		AudienceCollection audiences = currentAudienceManager.Audiences;
		SiteContext currentSiteContext = ProfileAdminPage.CurrentSiteContext;
		lblTotalAudiencesCount.Text = AdminUIGlobal.ToStringWithNumberFormat(audiences.Count, currentSiteContext, 0);
		lblChangedTotal.Text = AdminUIGlobal.ToStringWithNumberFormat(AudienceUIGlobal.GetUnCompiledCount(audiences), currentSiteContext, 0);
	}
}
