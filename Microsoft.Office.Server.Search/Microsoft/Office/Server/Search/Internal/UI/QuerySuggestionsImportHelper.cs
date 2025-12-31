using System;
using System.Globalization;
using System.IO;
using System.Web;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

internal class QuerySuggestionsImportHelper
{
	private LanguageResourceType typeOfPhrases = LanguageResourceType.QuerySuggestionAlwaysSuggest;

	private CultureInfo culture;

	private Guid tenantId;

	private RankingManager ranking;

	private Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionImport page;

	public QuerySuggestionsImportHelper(RankingManager ranking, Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionImport page)
	{
		this.ranking = ranking;
		this.page = page;
	}

	private void InitializeCulture(string lang)
	{
		try
		{
			culture = new CultureInfo(lang);
		}
		catch (Exception)
		{
			throw new ArgumentException(lang);
		}
	}

	public void LoadSettings()
	{
		tenantId = Microsoft.Office.Server.Search.Internal.UI.QuerySuggestionsSettingsHelper.GetTenantIdFromContext();
		string text = page.Request.QueryString["type"];
		if (!string.IsNullOrEmpty(text))
		{
			if (text == "blocklist")
			{
				typeOfPhrases = LanguageResourceType.QuerySuggestionBlockList;
			}
			else
			{
				if (!(text == "alwayssuggest"))
				{
					throw new ArgumentException("type");
				}
				typeOfPhrases = LanguageResourceType.QuerySuggestionAlwaysSuggest;
			}
		}
		string text2 = page.Request.QueryString["lang"];
		culture = CultureInfo.CurrentCulture;
		if (string.IsNullOrEmpty(text2))
		{
			if (page.Request.UserLanguages != null && page.Request.UserLanguages.Length > 0)
			{
				InitializeCulture(page.Request.UserLanguages[0]);
			}
		}
		else
		{
			InitializeCulture(text2);
		}
		string empty = string.Empty;
		empty = ((typeOfPhrases != LanguageResourceType.QuerySuggestionAlwaysSuggest) ? string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QuerySuggestionImportFile_BlockList_Label), new object[1] { Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetQueryLanguageDisplayName(culture.LCID) }) : string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QuerySuggestionImportFile_AlwaysSuggest_Label), new object[1] { Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetQueryLanguageDisplayName(culture.LCID) }));
		page.ImportFileLabel.Text = SPHttpUtility.HtmlEncode(empty);
		page.ImportFile.Attributes["title"] = HttpEncodingUtility.HtmlAttributeEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QuerySuggestionImportFile_Tooltip));
		string valueToEncode = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QuerySuggestionImport_PageTitle_Text);
		page.PageHeader.Text = SPHttpUtility.HtmlEncode(valueToEncode);
		page.PageTitle.Text = SPHttpUtility.HtmlEncode(valueToEncode);
		page.BtnCancel.Attributes["Title"] = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_Cancel_Button_Text));
		page.BtnOk.Attributes["Title"] = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_OK_Button_Text));
		page.ImportFile.Focus();
	}

	public void ImportFile()
	{
		if (ValidateFile())
		{
			try
			{
				StreamReader streamReader = new StreamReader(page.ImportFile.PostedFile.InputStream);
				LanguageResourcePhraseList languageResourcePhraseList = null;
				switch (typeOfPhrases)
				{
				case LanguageResourceType.QuerySuggestionBlockList:
					languageResourcePhraseList = ranking.LanguageResources[culture.LCID].QuerySuggestionsBlockList;
					break;
				case LanguageResourceType.QuerySuggestionAlwaysSuggest:
					languageResourcePhraseList = ranking.LanguageResources[culture.LCID].QuerySuggestionsAlwaysSuggestList;
					break;
				}
				languageResourcePhraseList.RemoveAllPhrases();
				while (true)
				{
					string text = streamReader.ReadLine();
					if (text != null)
					{
						text = text.Trim();
						while (text.Length > 0 && text[0] == '"')
						{
							text = text.Substring(1);
						}
						while (text.Length > 0 && text[text.Length - 1] == '"')
						{
							text = text.Substring(0, text.Length - 1);
						}
						if (text.Length != 0)
						{
							languageResourcePhraseList.AddPhrase(Guid.Empty, text, string.Empty);
						}
						continue;
					}
					break;
				}
			}
			catch (ArgumentOutOfRangeException)
			{
				page.QuerySuggestionImportFileValidator.IsValid = false;
				page.QuerySuggestionImportFileValidator.ErrorMessage = string.Format(CultureInfo.CurrentUICulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IBRESTQueryTextTooLong), new object[1] { 128 });
				return;
			}
			catch (ArgumentException)
			{
				page.QuerySuggestionImportFileValidator.IsValid = false;
				page.QuerySuggestionImportFileValidator.ErrorMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QuerySuggestionImport_DuplicatePhraseError);
				return;
			}
			catch (Exception ex3)
			{
				string format = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QuerySuggestionImport_ErrorFormat);
				page.QuerySuggestionImportFileValidator.ErrorMessage = string.Format(CultureInfo.CurrentUICulture, format, new object[1] { ex3.Message });
				page.QuerySuggestionImportFileValidator.IsValid = false;
				return;
			}
			Redirect();
		}
		else
		{
			page.QuerySuggestionImportFileValidator.IsValid = false;
		}
	}

	protected bool ValidateFile()
	{
		if (page.ImportFile.PostedFile != null)
		{
			return true;
		}
		return false;
	}

	public void Redirect()
	{
		string text = string.Empty;
		if (page.PageLevelParam.Length > 0)
		{
			text = "?" + page.PageLevelParam;
		}
		if (page.PageLevel == SearchObjectLevel.Ssa)
		{
			SPUtility.Redirect(page.FormatPageUrl("querysuggestionsettings.aspx" + text), SPRedirectFlags.Static, HttpContext.Current);
		}
		else
		{
			SPUtility.Redirect(page.FormatPageUrl("searchadmin/querysuggestionsettings.aspx" + text), SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
		}
	}
}
