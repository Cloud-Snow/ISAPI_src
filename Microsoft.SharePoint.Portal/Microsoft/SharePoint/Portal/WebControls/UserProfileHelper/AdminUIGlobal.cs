using System;
using System.Globalization;
using System.Text;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls.UserProfileHelper;

internal class AdminUIGlobal
{
	public static string GetScheduleString(UserProfileApplicationJob job)
	{
		string result = StringResourceManager.GetString(LocStringId.ProfileAdminMain_ProfImp_Schedule_LinkText_Text);
		try
		{
			using (ServerApplication.BeginSecurityContext())
			{
				if (job == null || job.IsDisabled)
				{
					result = StringResourceManager.GetString(LocStringId.ProfileAdminMain_ProfImp_Schedule_Disable_Text);
				}
				else if (!(job.Schedule is SPOneTimeSchedule))
				{
					if (job.Schedule is SPMonthlySchedule)
					{
						SPMonthlySchedule sPMonthlySchedule = job.Schedule as SPMonthlySchedule;
						DateTime dateTimeForSchedule = ScheduledJobHelper.GetDateTimeForSchedule(sPMonthlySchedule.BeginDay, sPMonthlySchedule.BeginHour);
						result = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.Schedule_Monthly_Text), new object[2]
						{
							dateTimeForSchedule.Day.ToString(CultureInfo.InvariantCulture),
							GetHourFormattedString(dateTimeForSchedule.Hour)
						});
					}
					else if (job.Schedule is SPWeeklySchedule)
					{
						SPWeeklySchedule sPWeeklySchedule = job.Schedule as SPWeeklySchedule;
						DateTime dateTimeForSchedule2 = ScheduledJobHelper.GetDateTimeForSchedule(sPWeeklySchedule.BeginDayOfWeek, sPWeeklySchedule.BeginHour);
						result = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.Schedule_Weekly_Text), new object[2]
						{
							GetDayOfWeek(dateTimeForSchedule2.DayOfWeek),
							GetHourFormattedString(dateTimeForSchedule2.Hour)
						});
					}
					else if (job.Schedule is SPDailySchedule)
					{
						SPDailySchedule sPDailySchedule = job.Schedule as SPDailySchedule;
						DateTime dateTimeForSchedule3 = ScheduledJobHelper.GetDateTimeForSchedule(sPDailySchedule.BeginHour);
						result = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.Schedule_Daily_Text), new object[1] { GetHourFormattedString(dateTimeForSchedule3.Hour) });
					}
					else
					{
						result = job.Schedule.ToString();
					}
				}
			}
		}
		catch
		{
			throw;
		}
		return result;
	}

	private static string GetDayOfWeek(DayOfWeek day)
	{
		return day switch
		{
			DayOfWeek.Sunday => StringResourceManager.GetString(LocStringId.AudienceSchedule_Sunday_Text), 
			DayOfWeek.Monday => StringResourceManager.GetString(LocStringId.AudienceSchedule_Monday_Text), 
			DayOfWeek.Tuesday => StringResourceManager.GetString(LocStringId.AudienceSchedule_Tuesday_Text), 
			DayOfWeek.Wednesday => StringResourceManager.GetString(LocStringId.AudienceSchedule_Wednesday_Text), 
			DayOfWeek.Thursday => StringResourceManager.GetString(LocStringId.AudienceSchedule_Thursday_Text), 
			DayOfWeek.Friday => StringResourceManager.GetString(LocStringId.AudienceSchedule_Friday_Text), 
			DayOfWeek.Saturday => StringResourceManager.GetString(LocStringId.AudienceSchedule_Saturday_Text), 
			_ => string.Empty, 
		};
	}

	private static string GetHourFormattedString(int hour)
	{
		SiteInfo siteInfo = SiteInfo.GetSiteInfo();
		DateTime dateTime = DateTime.Today.AddHours(hour);
		string text = (siteInfo.Use24HourTime ? "HH:mm" : "hh:mm tt");
		return dateTime.ToString(text, siteInfo.SiteCulture.DateTimeFormat);
	}

	internal static string GetPropertyPrivacyPolicyLocalizedString(PrivacyPolicy policy)
	{
		return policy switch
		{
			PrivacyPolicy.Mandatory => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditProperty_Policy_Mandatory_Text), 
			PrivacyPolicy.OptIn => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditProperty_Policy_Opt_Text), 
			PrivacyPolicy.OptOut => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditProperty_Policy_Opt_Text), 
			PrivacyPolicy.Disabled => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditProperty_Policy_Disabled_Text), 
			_ => throw new InvalidValueException(StringResourceManager.GetString(LocStringId.Exception_ProfileControlGlobal_cs0)), 
		};
	}

	internal static string GetPrivacyPolicyLocalizedStringForProperty(PrivacyPolicy policy)
	{
		return policy switch
		{
			PrivacyPolicy.Mandatory => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditProperty_Policy_Mandatory_Text), 
			PrivacyPolicy.OptIn => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditProperty_Policy_OptIn_Text), 
			PrivacyPolicy.OptOut => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditProperty_Policy_OptOut_Text), 
			PrivacyPolicy.Disabled => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditProperty_Policy_Disabled_Text), 
			_ => throw new InvalidValueException(StringResourceManager.GetString(LocStringId.Exception_ProfileControlGlobal_cs0)), 
		};
	}

	internal static string GetPrivacyPolicyLocalizedStringNonProperty(PrivacyPolicy policy)
	{
		return policy switch
		{
			PrivacyPolicy.Mandatory => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditProperty_Policy_Enabled_Text), 
			PrivacyPolicy.Disabled => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditProperty_Policy_Disabled_Text), 
			_ => throw new InvalidValueException(StringResourceManager.GetString(LocStringId.Exception_ProfileControlGlobal_cs0)), 
		};
	}

	internal static string GetLocalizedDSTypeString(ConnectionType type)
	{
		if (!Enum.IsDefined(typeof(ConnectionType), type))
		{
			throw new InvalidValueException(StringResourceManager.GetString(LocStringId.Exception_ProfileControlGlobal_cs1));
		}
		return type switch
		{
			ConnectionType.LdapEdirectory => StringResourceManager.GetString(LocStringId.ProfileAdmin_MgrDSServer_Type_LDAPNovellEDirectory_Text), 
			ConnectionType.ActiveDirectory => StringResourceManager.GetString(LocStringId.ProfileAdmin_MgrDSServer_Type_AD_Text), 
			ConnectionType.ActiveDirectoryLogon => StringResourceManager.GetString(LocStringId.ProfileAdmin_MgrDSServer_Type_ADL_Text), 
			ConnectionType.ActiveDirectoryResource => StringResourceManager.GetString(LocStringId.ProfileAdmin_MgrDSServer_Type_ADR_Text), 
			ConnectionType.BusinessDataCatalog => StringResourceManager.GetString(LocStringId.ProfileAdmin_MgrDSServer_Type_AR_Text), 
			ConnectionType.LdapIBMDirectoryServer => StringResourceManager.GetString(LocStringId.ProfileAdmin_MgrDSServer_Type_LDAPIBMDirectory_Text), 
			ConnectionType.LdapIPlanet => StringResourceManager.GetString(LocStringId.ProfileAdmin_MgrDSServer_Type_LDAPIPlanet_Text), 
			ConnectionType.ActiveDirectoryImport => StringResourceManager.GetString(LocStringId.ProfileAdmin_MgrDSServer_Type_ADImport_Text), 
			_ => string.Empty, 
		};
	}

	public static void Redirect(Page pg, string strFileName)
	{
		SPUtility.Redirect(GetPageUrl(strFileName), SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	public static void Redirect(string strFileName)
	{
		SPUtility.RedirectValidate(GetPageUrl(strFileName), HttpContext.Current);
	}

	public static string GetPageUrl(string strFileName)
	{
		string text = null;
		if (PageContext.ServerAdminPage != PageInfo.GetPageInfo().PageContext)
		{
			return ResourceFilePath.LayoutsPageUrlWithSubWebAndTenantCheck(strFileName);
		}
		return ResourceFilePath.GlobalAdminPageUrl(strFileName);
	}

	public static void RenderIMPawn(HtmlTextWriter HtwWriter, string ID, string strEmail, string sipAddress, bool fShowOfflinePawn)
	{
		string text = ((!string.IsNullOrEmpty(sipAddress)) ? ",type=sip" : ",type=smtp");
		sipAddress = (string.IsNullOrEmpty(sipAddress) ? strEmail : sipAddress);
		sipAddress = (string.IsNullOrEmpty(sipAddress) ? string.Empty : sipAddress);
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			HtwWriter.Write(string.Format(CultureInfo.InvariantCulture, "<span class='ms-imnSpan'><a href='#' onclick='IMNImageOnClick(event);return false;' class='ms-imnlink'><span class='ms-spimn-presenceWrapper ms-imnImg ms-spimn-imgSize-10x10'><img title='' alt='' name='imnmark' class='ms-spimn-img ms-spimn-presence-disconnected-10x10x32' src='/{0}/images/spimn.png' showofflinepawn='1' sip='{1}' id='imn_{2}{3}' onload=\"var _This = this; SP.SOD.executeFunc('portal.js', 'QueuePopulateIMNRC', function(){{QueuePopulateIMNRC('{4}',_This);}});\" /></span></a></span>", SPUtility.ContextLayoutsFolder, sipAddress, ID, text, sipAddress));
			return;
		}
		HtwWriter.AddAttribute(HtmlTextWriterAttribute.Border, "0");
		HtwWriter.AddAttribute(HtmlTextWriterAttribute.Width, "12");
		HtwWriter.AddAttribute(HtmlTextWriterAttribute.Height, "12");
		HttpBrowserCapabilities browser = HttpContext.Current.Request.Browser;
		string strImageFileName = (browser.ActiveXControls ? "imnhdr.gif" : "blank.gif");
		HtwWriter.AddAttribute(HtmlTextWriterAttribute.Src, ResourceFilePath.SharedImageUrl(strImageFileName));
		HtwWriter.AddAttribute(HtmlTextWriterAttribute.Alt, string.Empty);
		if (SPControl.GetContextWeb(HttpContext.Current).EffectivePresenceEnabled)
		{
			HtwWriter.AddAttribute("onload", "var _This = this;SP.SOD.executeFunc('portal.js', 'QueuePopulateIMNRC', function(){QueuePopulateIMNRC('" + SPHttpUtility.EcmaScriptStringLiteralEncode(SPHttpUtility.EcmaScriptStringLiteralEncode(sipAddress)) + "', _This);});");
			HtwWriter.AddAttribute("name", "imnmark");
		}
		HtwWriter.AddAttribute("ShowOfflinePawn", fShowOfflinePawn ? "1" : "0");
		HtwWriter.AddAttribute(HtmlTextWriterAttribute.Id, ID + "_im" + text);
		HtwWriter.RenderBeginTag(HtmlTextWriterTag.Img);
		HtwWriter.RenderEndTag();
	}

	public static void RenderIMPawn(StringBuilder sbIMPawn, string ID, string strEmail, string sipAddress, bool fShowOfflinePawn, bool fAlignLeft)
	{
		string text = ((!string.IsNullOrEmpty(sipAddress)) ? ",type=sip" : ",type=smtp");
		sipAddress = (string.IsNullOrEmpty(sipAddress) ? strEmail : sipAddress);
		sipAddress = (string.IsNullOrEmpty(sipAddress) ? string.Empty : sipAddress);
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			sbIMPawn.AppendFormat(CultureInfo.InvariantCulture, "<span class='ms-imnSpan'><a href='#' onclick='IMNImageOnClick(event);return false;' class='ms-imnlink'><span class='ms-spimn-presenceWrapper ms-imnImg ms-spimn-imgSize-10x10'><img title='' alt='' name='imnmark' class='ms-spimn-img ms-spimn-presence-disconnected-10x10x32' src='/{0}/images/spimn.png' showofflinepawn='1' sip='{1}' id='imn_{2}{3}' onload=\"var _This = this; SP.SOD.executeFunc('portal.js', 'QueuePopulateIMNRC', function(){{QueuePopulateIMNRC('{4}',_This);}});\" /></span></a></span>", SPUtility.ContextLayoutsFolder, sipAddress, ID, text, sipAddress);
			return;
		}
		sbIMPawn.Append("<img border=\"0\" height=12 width=12 src=\"");
		HttpBrowserCapabilities browser = HttpContext.Current.Request.Browser;
		string strImageFileName = (browser.ActiveXControls ? "imnhdr.gif" : "blank.gif");
		sbIMPawn.Append(SPHttpUtility.HtmlUrlAttributeEncode(ResourceFilePath.SharedImageUrl(strImageFileName)));
		sbIMPawn.Append("\" ");
		sbIMPawn.Append("alt=\"" + StringResourceManager.GetString(LocStringId.ProfileAdmin_IMPawn_Status_Indicator));
		sbIMPawn.Append("\" ");
		if (fAlignLeft)
		{
			sbIMPawn.Append("align=left ");
		}
		if (SPControl.GetContextWeb(HttpContext.Current).EffectivePresenceEnabled)
		{
			sbIMPawn.Append("onload=\"");
			sbIMPawn.Append("var _This = this; SP.SOD.executeFunc('portal.js', 'QueuePopulateIMNRC', function(){QueuePopulateIMNRC('" + SPHttpUtility.EcmaScriptStringLiteralEncode(SPHttpUtility.EcmaScriptStringLiteralEncode(sipAddress)) + "',_This);});");
			sbIMPawn.Append("\" name=\"imnmark\" ");
		}
		sbIMPawn.Append("ShowOfflinePawn=" + (fShowOfflinePawn ? "1" : "0") + " id=\"");
		sbIMPawn.Append(HttpEncodingUtility.HtmlAttributeEncode(ID));
		sbIMPawn.Append("_im");
		sbIMPawn.Append(text);
		sbIMPawn.Append("\" />");
	}

	public static void RenderIMPawn(StringBuilder sbIMPawn, string ID, string strEmail, string sipAddress, bool fShowOfflinePawn)
	{
		RenderIMPawn(sbIMPawn, ID, strEmail, sipAddress, fShowOfflinePawn, fAlignLeft: false);
	}

	public static string RenderIMPawn(string ID, string strEmail, string sipAddress, bool fShowOfflinePawn)
	{
		return RenderIMPawn(ID, strEmail, sipAddress, fShowOfflinePawn, fAlignLeft: false);
	}

	public static string RenderIMPawn(string ID, string strEmail, string sipAddress, bool fShowOfflinePawn, bool fAlignLeft)
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		RenderIMPawn(stringBuilder, ID, strEmail, sipAddress, fShowOfflinePawn, fAlignLeft);
		return stringBuilder.ToString();
	}
}
