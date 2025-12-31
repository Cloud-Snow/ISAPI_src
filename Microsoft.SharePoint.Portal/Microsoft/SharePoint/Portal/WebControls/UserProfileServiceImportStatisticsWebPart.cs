using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Security;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.UserProfiles.ADImport;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.UserProfiles.AdminUI;
using Microsoft.SharePoint.Portal.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileServiceImportStatisticsWebPart : UserProfileServiceStatisticsWebPartBase
{
	internal const string ID_ACTION = "__SYNCACTION__";

	internal const string ACTION_STOP = "STOP";

	internal const string ACTION_PAUSEADIMPORT = "PAUSE";

	internal const string ACTION_RESUMEADIMPORT = "RESUME";

	private SPObjectStatus m_FIMStatus;

	private SynchronizationStatus syncStatus;

	private bool isSyncRunning;

	private LocStringId statusStringId;

	private LocStringId runningActionStringVal;

	private string m_strIncrSche;

	private bool isADImportEnabled;

	private bool noILMUsed;

	public UserProfileServiceImportStatisticsWebPart()
	{
	}

	protected override void OnInit(object sender, EventArgs e)
	{
		SPPageContentManager.RegisterHiddenField(Page, "__SYNCACTION__", "");
		string key = "_stopprofilesynchronizationjs";
		if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, key))
		{
			SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), key, _StopProfileSynchronizationJS());
		}
	}

	protected static void StopSynchronization()
	{
		try
		{
			using (DS.getRevertedSecurityContextIfUnderWebContext())
			{
				if (ProfileAdminPage.CurrentApplication != null)
				{
					new UserProfileConfigManager(ProfileAdminPage.CurrentApplicationProxy, ProfileAdminPage.CurrentPartitionId)?.StopSynchronization();
				}
			}
		}
		catch (Exception)
		{
			throw;
		}
	}

	protected static void PauseADImport()
	{
		try
		{
			using (DS.getRevertedSecurityContextIfUnderWebContext())
			{
				if (ProfileAdminPage.CurrentApplication != null)
				{
					UserProfileApplication currentApplication = ProfileAdminPage.CurrentApplication;
					UserProfileADImportJob job = currentApplication.GetJob<UserProfileADImportJob>();
					if (job != null)
					{
						job.IsDisabled = true;
						job.Update();
					}
				}
			}
		}
		catch (Exception)
		{
			throw;
		}
	}

	protected static void ResumeADImport()
	{
		try
		{
			using (DS.getRevertedSecurityContextIfUnderWebContext())
			{
				if (ProfileAdminPage.CurrentApplication != null)
				{
					UserProfileApplication currentApplication = ProfileAdminPage.CurrentApplication;
					UserProfileADImportJob job = currentApplication.GetJob<UserProfileADImportJob>();
					if (job != null)
					{
						job.IsDisabled = false;
						job.Update();
					}
				}
			}
		}
		catch (Exception)
		{
			throw;
		}
	}

	private static string _StopProfileSynchronizationJS()
	{
		using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
		{
			StringBuilder stringBuilder = new StringBuilder(1024);
			UserProfileApplication currentApplication = ProfileAdminPage.CurrentApplication;
			ArrayList arrayList = new ArrayList();
			string text = currentApplication.DumpSynchronizationStatusToFile();
			if (!string.IsNullOrEmpty(text))
			{
				FileInfo fileInfo = new FileInfo(text);
				if (fileInfo.Exists)
				{
					StreamReader streamReader = null;
					try
					{
						streamReader = fileInfo.OpenText();
						string text2 = "";
						while ((text2 = streamReader.ReadLine()) != null)
						{
							arrayList.Add(text2);
						}
					}
					catch (Exception)
					{
					}
					finally
					{
						streamReader?.Close();
					}
				}
			}
			stringBuilder.AppendLine("\r\n                            function StopProfileSynchronization()\r\n                            {\r\n                                if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.ProfileAdmin_SyncNow_StopSync_Text)) + "'))\r\n                                {\r\n                                     document.forms[0].elements[\"" + SPHttpUtility.NoEncode("__SYNCACTION__") + "\"].value = \"" + SPHttpUtility.NoEncode("STOP") + "\"; \r\n                                     document.forms[0].submit();\r\n                                }\r\n                            }\r\n                         ");
			stringBuilder.AppendLine("\r\n                            function PauseProfileADImport()\r\n                            {\r\n                                if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.ProfileAdminMain_ADImport_Pause_Text)) + "'))\r\n                                {\r\n                                     document.forms[0].elements[\"" + SPHttpUtility.NoEncode("__SYNCACTION__") + "\"].value = \"" + SPHttpUtility.NoEncode("PAUSE") + "\"; \r\n                                     document.forms[0].submit();\r\n                                }\r\n                            }\r\n                         ");
			stringBuilder.AppendLine("\r\n                            function ResumeProfileADImport()\r\n                            {\r\n                                if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.ProfileAdminMain_ADImport_Resume_Text)) + "'))\r\n                                {\r\n                                     document.forms[0].elements[\"" + SPHttpUtility.NoEncode("__SYNCACTION__") + "\"].value = \"" + SPHttpUtility.NoEncode("RESUME") + "\"; \r\n                                     document.forms[0].submit();\r\n                                }\r\n                            }\r\n                         ");
			stringBuilder.AppendLine("\r\n                            function ShowSynchronizationStatus()\r\n                            {\r\n                        ");
			if (arrayList != null && arrayList.Count > 0)
			{
				stringBuilder.AppendLine("\r\n                            wnd = window.open('', '', 'status=no, menubar=no, resizable=no, scrollbars=yes, toolbar=no, location=no, directories=no');\r\n                    ");
				foreach (string item in arrayList)
				{
					stringBuilder.AppendLine("\r\n                        wnd.document.writeln(\"" + item + "\" );\r\n                        wnd.document.writeln('<br>');\r\n                    ");
				}
			}
			stringBuilder.AppendLine("\r\n                        }\r\n                ");
			return stringBuilder.ToString();
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		if (!m_HideWebpart)
		{
			StopProcessingRequestIfNotNeeded();
			writer.WriteLine("<table width=\"100%\" cellspacing='0' cellpadding='0' border='0'>");
			string sectionTitle = StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_Import_Title);
			UserProfileServiceStatisticsWebPartBase.RenderSectionHeader(sectionTitle, writer);
			RenderSectionContents(writer);
			writer.WriteLine("</table>");
		}
	}

	internal override void _LoadStatusAndSettings()
	{
		if (!ProfileAdminPage.CurrentApplicationProxy.CheckAdministrationAccess(UserProfileApplicationAdminRights.ManageProfiles))
		{
			m_HideWebpart = true;
			return;
		}
		if (ProfileAdminPage.CurrentApplicationProxy.IsUpscaleILMUsed)
		{
			m_Upscale = true;
			return;
		}
		if (Page.IsPostBack)
		{
			string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "__SYNCACTION__", SPRequestParameterSource.Form);
			if (value != null)
			{
				switch (value.Trim())
				{
				case "STOP":
					StopSynchronization();
					break;
				case "PAUSE":
					PauseADImport();
					break;
				case "RESUME":
					ResumeADImport();
					break;
				}
			}
		}
		UserProfileApplication currentApplication = ProfileAdminPage.CurrentApplication;
		using (DS.getRevertedSecurityContextIfUnderWebContext())
		{
			SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
			bool allowUnsafeUpdates = contextWeb.AllowUnsafeUpdates;
			try
			{
				contextWeb.AllowUnsafeUpdates = true;
				if (!ProfileAdminPage.CurrentApplication.NoILMUsed)
				{
					noILMUsed = false;
					isADImportEnabled = false;
					ProfileSynchronizationServiceInstance iLMService = currentApplication.GetILMService();
					if (iLMService == null)
					{
						m_FIMStatus = SPObjectStatus.Offline;
					}
					else
					{
						m_FIMStatus = iLMService.Status;
					}
					UserProfileImportJob job = currentApplication.GetJob<UserProfileImportJob>();
					m_strIncrSche = AdminUIGlobal.GetScheduleString(job);
					isSyncRunning = job.IsSynchronizationRunning;
					if (isSyncRunning)
					{
						if (currentApplication.SynchronizationRunStopping)
						{
							statusStringId = LocStringId.ContentSource_StatusCrawlStopping_Text;
						}
						else
						{
							statusStringId = LocStringId.ProfileAdminMain_ProfImp_Status_Importing_Text;
						}
					}
					else
					{
						statusStringId = LocStringId.ProfileAdminMain_ProfImp_Status_Idle_Text;
					}
					syncStatus = job.SynchronizationStatus;
					return;
				}
				m_FIMStatus = SPObjectStatus.Offline;
				syncStatus = null;
				isSyncRunning = false;
				noILMUsed = true;
				isADImportEnabled = false;
				UserProfileADImportJob job2 = currentApplication.GetJob<UserProfileADImportJob>();
				if (!(job2 != null))
				{
					return;
				}
				isADImportEnabled = true;
				m_strIncrSche = AdminUIGlobal.GetScheduleString(job2);
				if (!job2.IsDisabled)
				{
					isSyncRunning = UserProfileImportJob.IsTimerJobRunning(job2);
					if (isSyncRunning)
					{
						if (currentApplication.SynchronizationRunStopping)
						{
							statusStringId = LocStringId.ContentSource_StatusCrawlStopping_Text;
							return;
						}
						statusStringId = LocStringId.ProfileAdminMain_ProfImp_Status_Importing_Text;
						runningActionStringVal = LocStringId.ProfileAdminMain_ADImport_Pause_Text;
					}
					else
					{
						statusStringId = LocStringId.ProfileAdminMain_ProfImp_Status_Idle_Text;
					}
				}
				else
				{
					runningActionStringVal = LocStringId.ProfileAdminMain_ADImport_Resume_Text;
				}
			}
			finally
			{
				contextWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
			}
		}
	}

	private void RenderSectionContents(HtmlTextWriter writer)
	{
		if (m_Upscale)
		{
			string valueToEncode = StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_Upscale);
			writer.Write("<tr class=\"ms-profilebody\"><td height=\"16px\" colspan=2>");
			SPHttpUtility.HtmlEncode(valueToEncode, writer);
			writer.WriteLine("</td></tr>");
			return;
		}
		if (m_FIMStatus != SPObjectStatus.Online)
		{
			string valueToEncode2 = "";
			if (m_FIMStatus != SPObjectStatus.Offline)
			{
				valueToEncode2 = ((m_FIMStatus != SPObjectStatus.Provisioning) ? StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_FIMUnavailable_Status) : StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_FIMProvisioning_Status));
			}
			else if (!noILMUsed)
			{
				valueToEncode2 = StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_FIMOffline_Status);
			}
			else if (isADImportEnabled)
			{
				writer.Write("<tr class=\"ms-profilebody\"><td height=\"16px\">");
				SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_Import_IncSched), writer);
				writer.WriteLine("</td><td>");
				SPHttpUtility.HtmlEncode(m_strIncrSche, writer);
				writer.WriteLine("</td></tr>");
				writer.Write("<tr class=\"ms-profilebody\"><td height=\"16px\">");
				SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_Import_Status), writer);
				writer.WriteLine("</td><td>");
				SPHttpUtility.HtmlEncode(StringResourceManager.GetString(statusStringId), writer);
				if (runningActionStringVal == LocStringId.ProfileAdminMain_ADImport_Pause_Text)
				{
					writer.WriteLine("</td><td>");
					writer.Write("<a style=\"padding-left:5px;\" href=\"javascript:PauseProfileADImport()\" >");
					SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.ProfileAdminMain_ADImport_Pause_Text), writer);
					writer.Write("</a>");
				}
				else if (runningActionStringVal == LocStringId.ProfileAdminMain_ADImport_Resume_Text)
				{
					writer.WriteLine("</td><td>");
					writer.Write("<a style=\"padding-left:5px;\" href=\"javascript:ResumeProfileADImport()\" >");
					SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.ProfileAdminMain_ADImport_Resume_Text), writer);
					writer.Write("</a>");
				}
				writer.WriteLine("</td></tr>");
			}
			else
			{
				valueToEncode2 = StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_ADImportOffline_Status);
			}
			writer.Write("<tr class=\"ms-profilebody\"><td height=\"16px\" colspan=2>");
			SPHttpUtility.HtmlEncode(valueToEncode2, writer);
			writer.WriteLine("</td></tr>");
			return;
		}
		writer.Write("<tr class=\"ms-profilebody\"><td height=\"16px\">");
		SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_Import_IncSched), writer);
		writer.WriteLine("</td><td>");
		SPHttpUtility.HtmlEncode(m_strIncrSche, writer);
		writer.WriteLine("</td></tr>");
		writer.Write("<tr class=\"ms-profilebody\"><td height=\"16px\">");
		SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_Import_Status), writer);
		writer.WriteLine("</td><td>");
		writer.Write("<a style=\"padding-left:5px;\" href=\"javascript:ShowSynchronizationStatus()\" >");
		SPHttpUtility.HtmlEncode(StringResourceManager.GetString(statusStringId), writer);
		writer.Write("</a>");
		if (statusStringId == LocStringId.ProfileAdminMain_ProfImp_Status_Importing_Text)
		{
			writer.WriteLine("</td><td>");
			writer.Write("<a style=\"padding-left:5px;\" href=\"javascript:StopProfileSynchronization()\" >");
			SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.IndexActions_Stop_Text), writer);
			writer.Write("</a>");
		}
		writer.WriteLine("</td></tr>");
		if (syncStatus == null)
		{
			return;
		}
		string valueToEncode3 = StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_Import_CurStage);
		string valueToEncode4 = StringResourceManager.GetString(LocStringId.IndicatorWebPart_DataConnection_Label_Text);
		foreach (SynchronizationRunStatus item in (IEnumerable<SynchronizationRunStatus>)syncStatus)
		{
			if (item.State == SynchronizationState.Running)
			{
				writer.Write("<tr class=\"ms-profilebody\"><td height=\"8px\">");
				writer.WriteLine("</td></tr>");
				if (!string.IsNullOrEmpty(item.ConnectionName) && string.Compare(item.ConnectionName, "MOSS", StringComparison.OrdinalIgnoreCase) != 0)
				{
					writer.Write("<tr class=\"ms-profilebody\"><td height=\"16px\">");
					SPHttpUtility.HtmlEncode(valueToEncode4, writer);
					writer.WriteLine("</td><td>");
					SPHttpUtility.HtmlEncode(item.ConnectionName, writer);
					writer.WriteLine("</td></tr>");
				}
				int num = checked(item.Adds + item.NoChanges + item.Updates + item.Deletes);
				string text = UserProfileConfigManager.GetSynchronizationStageString(item.Stage);
				if (num >= 0)
				{
					text = text + " (" + num + ")";
				}
				writer.Write("<tr class=\"ms-profilebody\"><td height=\"16px\">");
				SPHttpUtility.HtmlEncode(valueToEncode3, writer);
				writer.WriteLine("</td><td>");
				SPHttpUtility.HtmlEncode(text, writer);
				writer.WriteLine("</td></tr>");
			}
		}
	}
}
