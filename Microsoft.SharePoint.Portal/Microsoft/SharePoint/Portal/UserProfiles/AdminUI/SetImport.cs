using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.UserProfiles.ADImport;
using Microsoft.SharePoint.Portal.WebControls;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SetImport : ProfileAdminPage
{
	[Flags]
	private enum CommitStatus
	{
		Source = 1,
		Account = 2,
		Incremental = 4,
		FullSchedule = 0x100,
		IncrementalSchedule = 0x200
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormButtonAtBottom btnOK;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormButtonAtBottom btnCancel;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected SPSJobScheduler FullImportScheduler;

	private CommitStatus Commited;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SetImport()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		Commited = (CommitStatus)0;
		InitializeComponent();
		base.OnInit(e);
	}

	protected override bool CheckForExternalProfileSynchronization()
	{
		return true;
	}

	protected override bool CheckForSyncServiceRunning()
	{
		return !ProfileAdminPage.CurrentApplicationProxy.NoILMUsed;
	}

	private void InitializeComponent()
	{
		try
		{
			_InitSchedulerControl();
			btnOK.Click += ButtonOK_Click;
			btnCancel.Click += ButtonCancel_Click;
		}
		catch (NoJobServerException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_NoJobServerEntry_Text;
			btnOK.Visible = false;
		}
		catch (UnauthorizedAccessException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.Search_AccessDenied_Text;
		}
		catch (SchedulerException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_Scheduler_Error_Text;
		}
		catch (Exception ex4)
		{
			ULS.SendTraceTag(929593705u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SetImport.InitializeComponent(): {0}.", ex4);
			PageLevelError1.ErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_GeneralError_Text);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		try
		{
			if (!Page.IsPostBack)
			{
				_LoadDataSource();
			}
		}
		catch (NoJobServerException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_NoJobServerEntry_Text;
			btnOK.Visible = false;
		}
		catch (UnauthorizedAccessException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.Search_AccessDenied_Text;
		}
		catch (SchedulerException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_Scheduler_Error_Text;
		}
		catch (Exception ex4)
		{
			ULS.SendTraceTag(929593706u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SetImport.OnLoad(): {0}.", ex4);
			PageLevelError1.ErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_GeneralError_Text);
		}
		base.OnLoad(e);
	}

	private void ButtonOK_Click(object sender, EventArgs e)
	{
		try
		{
			if (Page.IsValid)
			{
				SearchAdminPageBase.SearchAdminCanaryValidate(fHasWriteOperations: true, fRedirectForInvalidCanary: true);
				_CommitSchedule();
			}
			else
			{
				PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_GeneralInputError_Text;
			}
		}
		catch (UnauthorizedAccessException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.Search_AccessDenied_Text;
		}
		catch (NoJobServerException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_NoJobServerEntry_Text;
		}
		catch (ImportInProgressException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_ImportInProgress_NoUpdateAllowedError_Text;
		}
		catch (SchedulerException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_Scheduler_Error_Text;
		}
		catch (DSServerDownException)
		{
			PageLevelError1.ErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_DSServerDownError_Text);
			return;
		}
		catch (DSAccessDeniedException)
		{
			PageLevelError1.ErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_DSAccessDeniedError_Text);
			return;
		}
		catch (AccountNotValidatedException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_GeneralInputError_Text;
		}
		catch (ThreadAbortException)
		{
			return;
		}
		catch (InvalidAccountException ex9)
		{
			PageLevelError1.ErrorText = ex9.Message;
		}
		catch (Exception ex10)
		{
			ULS.SendTraceTag(929593707u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SetImport.ButtonOK_Click(): {0}.", ex10);
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_Schedule_Commit_Error_Text;
		}
		if (PageLevelError1.ErrorText != null && PageLevelError1.ErrorText.Length > 0)
		{
			if (Commited == (CommitStatus)0)
			{
				PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_Scheduler_NoChange_Info_Text;
				return;
			}
			PageLevelError1.ErrorText = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ProfileAdmin_Scheduler_PartialChange_Info_Text), new object[1] { _getPartialCommitedDescription() });
		}
	}

	private void ButtonCancel_Click(object sender, EventArgs e)
	{
		ProfileAdminPage.RedirectToManageUserProfileServiceApplicationPage();
	}

	private string _getPartialCommitedDescription()
	{
		StringBuilder stringBuilder = new StringBuilder(40);
		int num = 0;
		checked
		{
			if ((Commited & CommitStatus.FullSchedule) > (CommitStatus)0)
			{
				num++;
				stringBuilder.Append(_getPartialCommitedItemDescription(num, LocStringId.ProfileAdmin_Schedule_FullImportSection_Title_Text));
			}
			if ((Commited & CommitStatus.IncrementalSchedule) > (CommitStatus)0)
			{
				num++;
				stringBuilder.Append(_getPartialCommitedItemDescription(num, LocStringId.ProfileAdmin_Schedule_IncrementalSection_Title_Text));
			}
			return stringBuilder.ToString();
		}
	}

	private string _getPartialCommitedItemDescription(int n, LocStringId lcidItemDesc)
	{
		return "(" + n.ToString(NumberFormatInfo.CurrentInfo) + ") " + StringResourceManager.GetString(lcidItemDesc) + " ";
	}

	private void _InitSchedulerControl()
	{
		try
		{
			using (ServerApplication.BeginSecurityContext())
			{
				if (!ProfileAdminPage.CurrentApplicationProxy.NoILMUsed)
				{
					FullImportScheduler.Job = ProfileAdminPage.CurrentApplication.GetJob<UserProfileImportJob>();
				}
				else
				{
					FullImportScheduler.Job = ProfileAdminPage.CurrentApplication.GetJob<UserProfileADImportJob>();
				}
			}
		}
		catch (Exception)
		{
			throw;
		}
	}

	private void _LoadDataSource()
	{
	}

	private void _CommitSchedule()
	{
		FullImportScheduler.Save();
		Commited |= CommitStatus.FullSchedule;
	}
}
