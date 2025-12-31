using System;
using System.Collections;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.UserProfiles.AdminUI;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Portal.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.Audience.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class Sched : ProfileAdminPage
{
	private const string strStartCompilation = "StartComp";

	private const string strAudienceName = "AudienceName";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputForm InputForm1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormButtonAtBottom btnOK;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormButtonAtBottom btnCancel;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected SPSJobScheduler AudienceCompileScheduler;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ArrayList PageLevelErrorText = new ArrayList();

	private bool fIsFirstLoad;

	private bool fStartCompilation
	{
		get
		{
			return (bool)ViewState["StartComp"];
		}
		set
		{
			ViewState["StartComp"] = value;
		}
	}

	private string AudienceName
	{
		get
		{
			if (ViewState["AudienceName"] != null)
			{
				return ViewState["AudienceName"].ToString();
			}
			return null;
		}
		set
		{
			ViewState["AudienceName"] = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public Sched()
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
		catch (Microsoft.SharePoint.Portal.WebControls.UIException ex)
		{
			PageLevelErrorText.Add(ex.Message);
		}
		catch (SchedulerException)
		{
			PageLevelErrorText.Add(StringResourceManager.GetString(LocStringId.ProfileAdmin_Scheduler_Error_Text));
		}
		catch (UnauthorizedAccessException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.Search_AccessDenied_Text;
		}
		catch (Exception ex4)
		{
			PageLevelErrorText.Add(StringResourceManager.GetString(LocStringId.AudienceAdmin_Error_General_Text));
			ULS.SendTraceTag(929593451u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AudienceScheduleUI.OnInit()", ex4);
		}
	}

	private void InitializeComponent()
	{
		try
		{
			using (ServerApplication.BeginSecurityContext())
			{
				AudienceCompileScheduler.Job = ProfileAdminPage.CurrentApplication.GetJob<AudienceCompilationJob>();
			}
		}
		catch (Exception)
		{
			throw;
		}
		btnOK.Click += ButtonOK_Click;
		btnCancel.Click += ButtonCancel_Click;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected override object LoadPageStateFromPersistenceMedium()
	{
		object result;
		try
		{
			result = base.LoadPageStateFromPersistenceMedium();
		}
		catch (Exception)
		{
			result = null;
			fIsFirstLoad = true;
		}
		return result;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		if (fIsFirstLoad || !Page.IsPostBack)
		{
			string value = SPRequestParameterUtility.GetValue<string>(base.Request, "__PAGEACTION__", SPRequestParameterSource.Form);
			fStartCompilation = value != null && string.Equals(value, "START");
			AudienceCompileScheduler.FirstLoad = true;
			string value2 = SPRequestParameterUtility.GetValue<string>(base.Request, "__AudienceName__", SPRequestParameterSource.Form);
			if (!string.IsNullOrEmpty(value2))
			{
				AudienceName = value2;
			}
		}
		base.OnLoad(e);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		bool flag = false;
		try
		{
			if ((fIsFirstLoad || !Page.IsPostBack) && fStartCompilation)
			{
				flag = true;
				_ = DateTime.Now;
				if (string.IsNullOrEmpty(AudienceName))
				{
					AudienceCompileScheduler.Run();
				}
				else
				{
					string[] array = (string[])Array.CreateInstance(typeof(string), 4);
					array[0] = ProfileAdminPage.CurrentApplication.Id.ToString();
					array[1] = "1";
					array[2] = "1";
					array[3] = AudienceName;
					AudienceJob.RunAudienceJob(array);
				}
			}
		}
		catch (Microsoft.SharePoint.Portal.WebControls.UIException ex)
		{
			PageLevelErrorText.Add(ex.Message);
		}
		catch (SchedulerException)
		{
			PageLevelErrorText.Add(StringResourceManager.GetString(LocStringId.ProfileAdmin_Scheduler_Error_Text));
		}
		catch (UnauthorizedAccessException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.Search_AccessDenied_Text;
		}
		catch (Exception ex4)
		{
			PageLevelErrorText.Add(StringResourceManager.GetString(LocStringId.AudienceAdmin_Error_General_Text));
			ULS.SendTraceTag(929593452u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AudienceScheduleUI.OnPreRender(): {0}.", ex4);
		}
		foreach (string item in PageLevelErrorText)
		{
			PageLevelError1.ErrorText = item;
		}
		if (flag)
		{
			if (PageLevelErrorText.Count > 0)
			{
				AdminUIGlobal.Redirect(this, HttpEncodingUtility.UrlPathEncode("Audience_Main.aspx") + "?" + SPHttpUtility.UrlKeyValueEncode("ErrorText", (string)PageLevelErrorText[0]));
			}
			else
			{
				SPUtility.Redirect(PageInfo.GetUrlReferer(), SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
			}
		}
		base.OnPreRender(e);
	}

	private void ButtonOK_Click(object sender, EventArgs e)
	{
		string valueCheckType = SPRequestParameterUtility.GetValueCheckType<Guid>(HttpContext.Current.Request, "ApplicationID");
		try
		{
			SPUtility.ValidateFormDigest();
			if (Page.IsValid)
			{
				AudienceCompileScheduler.Save();
				if (fStartCompilation)
				{
					AudienceCompileScheduler.Run();
				}
				AdminUIGlobal.Redirect(this, HttpEncodingUtility.UrlPathEncode("ManageUserProfileServiceApplication.aspx?") + SPHttpUtility.UrlKeyValueEncode("ApplicationID", valueCheckType));
			}
			else
			{
				PageLevelErrorText.Add(StringResourceManager.GetString(LocStringId.ProfileAdmin_GeneralInputError_Text));
			}
		}
		catch (Microsoft.SharePoint.Portal.WebControls.UIException ex)
		{
			PageLevelErrorText.Add(ex.Message);
		}
		catch (SchedulerException)
		{
			PageLevelErrorText.Add(StringResourceManager.GetString(LocStringId.ProfileAdmin_Scheduler_Error_Text));
		}
		catch (UnauthorizedAccessException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.Search_AccessDenied_Text;
		}
		catch (Exception ex4)
		{
			PageLevelErrorText.Add(StringResourceManager.GetString(LocStringId.AudienceAdmin_Error_General_Text));
			ULS.SendTraceTag(929593453u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AudienceScheduleUI.ButtonOK_Click(): {0}.", ex4);
		}
	}

	private void ButtonCancel_Click(object sender, EventArgs e)
	{
		string valueCheckType = SPRequestParameterUtility.GetValueCheckType<Guid>(HttpContext.Current.Request, "ApplicationID");
		AdminUIGlobal.Redirect(this, HttpEncodingUtility.UrlPathEncode("ManageUserProfileServiceApplication.aspx?") + SPHttpUtility.UrlKeyValueEncode("ApplicationID", valueCheckType));
	}
}
