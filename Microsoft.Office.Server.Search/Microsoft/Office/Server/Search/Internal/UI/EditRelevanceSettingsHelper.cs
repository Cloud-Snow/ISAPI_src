using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using Microsoft.Ceres.AnalysisEngine.Shared.Services;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

internal class EditRelevanceSettingsHelper
{
	private const float authorityLevel1 = 0f;

	private const float authorityLevel2 = 1f;

	private const float authorityLevel3 = 2f;

	private string authorityPagesLevel1;

	private string authorityPagesLevel2;

	private string authorityPagesLevel3;

	private string demotedSitesText;

	private RankingManager ranking;

	private Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings page;

	private string applicationName;

	private bool fCentralAdmin;

	public bool QuerySuggestionEnabled
	{
		get
		{
			return ranking.QuerySuggestionsEnabled;
		}
		set
		{
			ranking.QuerySuggestionsEnabled = value;
		}
	}

	public EditRelevanceSettingsHelper(RankingManager ranking, Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings page, string applicationName, bool fCentralAdmin)
	{
		this.ranking = ranking;
		this.page = page;
		this.applicationName = applicationName;
		this.fCentralAdmin = fCentralAdmin;
	}

	public void LoadSettings()
	{
		string text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_PageTitle_Text), new object[1] { applicationName }));
		page.PageTitle.Text = text;
		page.PageHeader.Text = text;
		this.ranking.AuthorityPages.Refresh();
		authorityPagesLevel1 = RetrieveAuthorityPages(0f);
		page.Level1Pages.Text = authorityPagesLevel1;
		page.Level1Pages.Focus();
		authorityPagesLevel2 = RetrieveAuthorityPages(1f);
		page.Level2Pages.Text = authorityPagesLevel2;
		authorityPagesLevel3 = RetrieveAuthorityPages(2f);
		page.Level3Pages.Text = authorityPagesLevel3;
		demotedSitesText = RetrieveDemotedSites();
		page.DemotedSites.Text = demotedSitesText;
		bool flag;
		if (fCentralAdmin)
		{
			Ranking ranking = (Ranking)this.ranking;
			int progress = ranking.Progress;
			string arg = ((progress == 100 || progress == 0) ? string.Empty : (" - " + progress.ToString() + '%'));
			string arg2 = string.Empty;
			flag = true;
			switch (ranking.Status)
			{
			case AnalysisState.Stopped:
				arg2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_AnalyticsStatus_Stopped_Text);
				break;
			case AnalysisState.Stopping:
				arg2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_AnalyticsStatus_Stopping_Text);
				flag = false;
				break;
			case AnalysisState.Starting:
				arg2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_AnalyticsStatus_Starting_Text);
				flag = false;
				break;
			case AnalysisState.Running:
				arg2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_AnalyticsStatus_Running_Text);
				flag = false;
				break;
			case AnalysisState.Paused:
				arg2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_AnalyticsStatus_Paused_Text);
				flag = false;
				break;
			case AnalysisState.EnginePaused:
				arg2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_AnalyticsStatus_EnginePaused_Text);
				flag = false;
				break;
			case AnalysisState.Pausing:
				arg2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_AnalyticsStatus_Pausing_Text);
				flag = false;
				break;
			case AnalysisState.Failed:
				arg2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_AnalyticsStatus_Failed_Text);
				break;
			case AnalysisState.Clearing:
				arg2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_AnalyticsStatus_Clearing_Text);
				flag = false;
				break;
			case AnalysisState.Resetting:
				flag = false;
				arg2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_AnalyticsStatus_Resetting_Text);
				break;
			case AnalysisState.FailModel:
				arg2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_AnalyticsStatus_FailModel_Text);
				break;
			case AnalysisState.DiskFull:
				arg2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_AnalyticsStatus_DiskFull_Text);
				flag = false;
				break;
			case AnalysisState.Backup:
				arg2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_AnalyticsStatus_Backup_Text);
				flag = false;
				break;
			case AnalysisState.Restore:
				arg2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_AnalyticsStatus_Restore_Text);
				flag = false;
				break;
			}
			page.AnalyticsStatus.LabelText = string.Format(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_AnalyticsStatus_Text), arg2, arg);
		}
		else
		{
			flag = false;
		}
		page.RefreshNow.Enabled = flag;
		page.RefreshNow.Checked = flag;
	}

	public bool SaveSettings()
	{
		bool flag = false;
		bool flag2 = false;
		bool flag3 = true;
		Dictionary<Uri, float> dictionary = new Dictionary<Uri, float>();
		Dictionary<Uri, int> dictionary2 = new Dictionary<Uri, int>();
		if (authorityPagesLevel1 != page.Level1Pages.Text || authorityPagesLevel2 != page.Level2Pages.Text || authorityPagesLevel3 != page.Level3Pages.Text)
		{
			flag = true;
			flag3 &= ParseAuthorityPages(dictionary, 0f, page.Level1Pages.Text, page.Level1PagesError);
			flag3 &= ParseAuthorityPages(dictionary, 1f, page.Level2Pages.Text, page.Level2PagesError);
			flag3 &= ParseAuthorityPages(dictionary, 2f, page.Level3Pages.Text, page.Level3PagesError);
		}
		if (demotedSitesText != page.DemotedSites.Text)
		{
			flag2 = true;
			flag3 &= ParseUrls(dictionary2, page.DemotedSites.Text, page.DemotedSitesError);
		}
		if (flag && flag3)
		{
			flag3 = UpdateAuthorityPages(dictionary);
		}
		if (flag2 && flag3)
		{
			flag3 = UpdateDemotedSites(dictionary2);
		}
		if (page.RefreshNow.Checked && flag3)
		{
			try
			{
				((Ranking)ranking).StartRankingUpdate(RankingUpdateType.QueryIndependentRankRefresh);
			}
			catch (Exception ex)
			{
				page.RefreshNowError.ErrorMessage = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FailedToStartRankingUpdate), ex.Message);
				page.RefreshNowError.IsValid = false;
				flag3 = false;
			}
		}
		return flag3;
	}

	private static bool ParseUrls(Dictionary<Uri, int> incomingUrls, string urls, InputFormCustomValidator validator)
	{
		char[] separator = new char[2] { '\n', '\r' };
		string text = string.Empty;
		try
		{
			string[] array = urls.Split(separator, StringSplitOptions.RemoveEmptyEntries);
			foreach (string text2 in array)
			{
				text = text2.Trim();
				if (text.Length > 0)
				{
					incomingUrls.Add(new Uri(text), 0);
				}
			}
		}
		catch (UriFormatException)
		{
			string format = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_InvalidUrl_Error);
			validator.ErrorMessage = string.Format(CultureInfo.InvariantCulture, format, new object[1] { text });
			validator.IsValid = false;
			return false;
		}
		catch (ArgumentException)
		{
			string format2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_DuplicateUrl_Error);
			validator.ErrorMessage = string.Format(CultureInfo.InvariantCulture, format2, new object[1] { text });
			validator.IsValid = false;
			return false;
		}
		return true;
	}

	private static bool ParseAuthorityPages(Dictionary<Uri, float> incomingPages, float level, string urls, InputFormCustomValidator validator)
	{
		char[] separator = new char[2] { '\n', '\r' };
		string text = string.Empty;
		try
		{
			string[] array = urls.Split(separator, StringSplitOptions.RemoveEmptyEntries);
			foreach (string text2 in array)
			{
				text = text2.Trim();
				if (text.Length > 0)
				{
					incomingPages.Add(new Uri(text), level);
				}
			}
		}
		catch (UriFormatException)
		{
			string format = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_InvalidUrl_Error);
			validator.ErrorMessage = string.Format(CultureInfo.InvariantCulture, format, new object[1] { text });
			validator.IsValid = false;
			return false;
		}
		catch (ArgumentException)
		{
			string format2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditRelevanceSettings_DuplicateUrl_Error);
			validator.ErrorMessage = string.Format(CultureInfo.InvariantCulture, format2, new object[1] { text });
			validator.IsValid = false;
			return false;
		}
		return true;
	}

	private static bool AuthorityLevelEquals(float pageLevel, float level)
	{
		return (double)pageLevel > (double)level - 0.005 && (double)pageLevel < (double)level + 0.005;
	}

	private void SetValidatorOnException(float level, Exception ex)
	{
		InputFormCustomValidator inputFormCustomValidator = (AuthorityLevelEquals(level, 0f) ? page.Level1PagesError : ((!AuthorityLevelEquals(level, 1f)) ? page.Level3PagesError : page.Level2PagesError));
		inputFormCustomValidator.ErrorMessage = ex.Message;
		inputFormCustomValidator.IsValid = false;
	}

	private string RetrieveAuthorityPages(float level)
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (AuthorityPage authorityPage in ranking.AuthorityPages)
		{
			if (AuthorityLevelEquals(authorityPage.Level, level))
			{
				stringBuilder.Append(authorityPage.Url.ToString());
				stringBuilder.Append("\n");
			}
		}
		return stringBuilder.ToString();
	}

	private bool UpdateAuthorityPages(Dictionary<Uri, float> incommingAuthorityPages)
	{
		List<AuthorityPage> list = new List<AuthorityPage>();
		foreach (AuthorityPage authorityPage in ranking.AuthorityPages)
		{
			if (incommingAuthorityPages.ContainsKey(authorityPage.Url))
			{
				float num = incommingAuthorityPages[authorityPage.Url];
				if (num != authorityPage.Level)
				{
					list.Add(authorityPage);
				}
				else
				{
					incommingAuthorityPages.Remove(authorityPage.Url);
				}
			}
			else
			{
				list.Add(authorityPage);
			}
		}
		foreach (AuthorityPage item in list)
		{
			try
			{
				item.Delete();
			}
			catch (Exception ex)
			{
				SetValidatorOnException(item.Level, ex);
				return false;
			}
		}
		foreach (KeyValuePair<Uri, float> incommingAuthorityPage in incommingAuthorityPages)
		{
			try
			{
				ranking.AuthorityPages.Create(incommingAuthorityPage.Key, incommingAuthorityPage.Value);
			}
			catch (Exception ex2)
			{
				SetValidatorOnException(incommingAuthorityPage.Value, ex2);
				return false;
			}
		}
		return true;
	}

	private string RetrieveDemotedSites()
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (DemotedSite demotedSite in ranking.DemotedSites)
		{
			stringBuilder.Append(demotedSite.Url.ToString());
			stringBuilder.Append("\n");
		}
		return stringBuilder.ToString();
	}

	private bool UpdateDemotedSites(Dictionary<Uri, int> incommingDemotedSites)
	{
		List<DemotedSite> list = new List<DemotedSite>();
		foreach (DemotedSite demotedSite in ranking.DemotedSites)
		{
			if (incommingDemotedSites.ContainsKey(demotedSite.Url))
			{
				incommingDemotedSites.Remove(demotedSite.Url);
			}
			else
			{
				list.Add(demotedSite);
			}
		}
		foreach (DemotedSite item in list)
		{
			try
			{
				item.Delete();
			}
			catch (Exception ex)
			{
				page.DemotedSitesError.ErrorMessage = ex.Message;
				page.DemotedSitesError.IsValid = false;
				return false;
			}
		}
		foreach (KeyValuePair<Uri, int> incommingDemotedSite in incommingDemotedSites)
		{
			try
			{
				ranking.DemotedSites.Create(incommingDemotedSite.Key);
			}
			catch (Exception ex2)
			{
				page.DemotedSitesError.ErrorMessage = ex2.Message;
				page.DemotedSitesError.IsValid = false;
				return false;
			}
		}
		return true;
	}
}
