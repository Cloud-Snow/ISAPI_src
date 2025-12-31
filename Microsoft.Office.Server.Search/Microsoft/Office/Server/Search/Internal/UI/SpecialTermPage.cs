using System;
using System.Collections;
using System.Collections.Specialized;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Infrastructure;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SpecialTermPage : SearchAdminPageBase
{
	protected PageLevelError pageLevelError;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox nameTextBox;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox synTextBox;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox definitionTextBox;

	protected PeopleEditor userPicker;

	protected DateTimeControl startDate;

	protected DateTimeControl endDate;

	protected DateTimeControl reviewDate;

	protected InputFormTable bestBetTable;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRequiredFieldValidator valName;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator keywordError;

	protected RegularExpressionValidator keywordDefinitionError;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator synonymsError;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator bestBetsError;

	protected SearchService searchService;

	protected Keywords specialTermManager;

	protected SPTimeZone timeZone;

	protected TextBoxLoc bestBet;

	protected TextBoxLoc removedBestBets;

	protected TextBoxLoc deletedBestBets;

	protected TextBoxLoc isHeaderAdded;

	protected TextBoxLoc userActions;

	protected TextBoxLoc keyword;

	protected ButtonLoc cmdHidden;

	protected Literal pageTitle;

	protected Literal pageHeader;

	private string editTerm;

	internal static char[] delimsMove = new char[1] { ',' };

	protected void OnClickCancel(object sender, EventArgs e)
	{
		SPUtility.Redirect("ListKeywords.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
	}

	private void Page_PreRender(object sender, EventArgs e)
	{
		RegisterScripts();
		PrepareBestBetsTable();
		string key = "bbScripts";
		if (!Page.ClientScript.IsClientScriptBlockRegistered(key))
		{
			string scriptLiteralToEncode = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddSpecialTerm_DeletePrompt_Text);
			StringBuilder stringBuilder = new StringBuilder(1024);
			stringBuilder.Append("<script language=\"JavaScript\" defer>");
			stringBuilder.Append("\r\n    function RemoveBestBet(url, rowNumber)\r\n     {\r\n        if (confirm('");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode));
			stringBuilder.Append("'))\r\n        {\r\n        document.forms[0].elements['" + userActions.ClientID + "'].value += 'd:'+ rowNumber +';';\r\n        document.forms[0].elements['" + removedBestBets.ClientID + "'].value += url +';';\r\n        document.forms[0].elements['" + cmdHidden.ClientID + "'].click();\r\n        }\r\n     }\r\n\r\n     function DeleteBestBet(url, rowNumber)\r\n     {\r\n        if (confirm('");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode));
			stringBuilder.Append("'))\r\n        {\r\n        document.forms[0].elements['" + userActions.ClientID + "'].value += 'd:'+ rowNumber +';';\r\n        document.forms[0].elements['" + deletedBestBets.ClientID + "'].value += url +';';\r\n        document.forms[0].elements['" + cmdHidden.ClientID + "'].click();\r\n        }\r\n     }\r\n\r\n     function _spBodyOnLoad()\r\n     {\r\n          document.forms[0].elements['" + nameTextBox.ClientID + "'].focus();\r\n     }\r\n                ");
			stringBuilder.Append("// -->\r\n                    </script>");
			Page.ClientScript.RegisterClientScriptBlock(GetType(), key, stringBuilder.ToString());
		}
		if (base.IsPostBack)
		{
			return;
		}
		startDate.ToolTip = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_StartDateColumn_Tooltip);
		startDate.ToolTip = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_StartDateColumn_Tooltip);
		endDate.ToolTip = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_EndDateColumn_Tooltip);
		reviewDate.ToolTip = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_ReviewDateColumn_Tooltip);
		if (editTerm == null)
		{
			pageTitle.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddSpecialTerm_PageTitle_Text);
			pageHeader.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddSpecialTerm_PageTitle_Text);
			startDate.SelectedDate = timeZone.LocalTimeToUTC(timeZone.UTCToLocalTime(DateTime.UtcNow).Date);
			return;
		}
		Keyword keyword = null;
		pageTitle.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditSpecialTerm_PageTitle_Text);
		pageHeader.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditSpecialTerm_PageTitle_Text);
		if (keyword == null)
		{
			keyword = specialTermManager.AllKeywords[editTerm];
		}
		nameTextBox.Text = keyword.Term;
		definitionTextBox.Text = keyword.Definition;
		if (!string.IsNullOrEmpty(keyword.Contact))
		{
			ArrayList arrayList = new ArrayList();
			PickerEntity pickerEntity = new PickerEntity();
			pickerEntity.Key = keyword.Contact;
			arrayList.Add(pickerEntity);
			userPicker.UpdateEntities(arrayList);
		}
		bool flag = true;
		foreach (Synonym synonym in keyword.Synonyms)
		{
			if (!flag)
			{
				Microsoft.SharePoint.Portal.WebControls.InputFormTextBox inputFormTextBox = synTextBox;
				inputFormTextBox.Text = inputFormTextBox.Text + ";" + synonym.Term;
			}
			else
			{
				synTextBox.Text += synonym.Term;
				flag = false;
			}
		}
		startDate.SelectedDate = keyword.StartDate;
		if (keyword.EndDate.Date != DateTime.MaxValue.Date)
		{
			endDate.SelectedDate = keyword.EndDate;
		}
		if (keyword.ReviewDate.Date != DateTime.MaxValue.Date)
		{
			reviewDate.SelectedDate = keyword.ReviewDate;
		}
	}

	private void PrepareBestBetsTable()
	{
		Keyword keyword = null;
		bestBetTable.Controls.Clear();
		isHeaderAdded.Text = "0";
		int num = 0;
		if (editTerm != null)
		{
			keyword = specialTermManager.AllKeywords[editTerm];
			BestBetCollection bestBets = keyword.BestBets;
			int count = bestBets.Count;
			foreach (BestBet item in bestBets)
			{
				if (isHeaderAdded.Text != "1")
				{
					AddHeaderToBestBetTable();
					isHeaderAdded.Text = "1";
					num++;
				}
				AddRowToBestTable(item.Title, item.Url.ToString(), Convert.ToString(num++, NumberFormatInfo.CurrentInfo), count, inSystem: true);
			}
		}
		if (!string.IsNullOrEmpty(bestBet.Text))
		{
			string[] array = bestBet.Text.Split(Microsoft.SharePoint.Portal.WebControls.SearchCommon.m_csdelimsST);
			for (int i = 0; i + 2 < array.Length; i += 3)
			{
				if (isHeaderAdded.Text != "1")
				{
					AddHeaderToBestBetTable();
					isHeaderAdded.Text = "1";
					num++;
				}
				AddRowToBestTable(HttpUtility.UrlDecode(array[i + 1]), HttpUtility.UrlDecode(array[i]), Convert.ToString(num + i, NumberFormatInfo.CurrentInfo), num + array.Length / 3, inSystem: false);
			}
		}
		if (userActions.Text != ";")
		{
			string[] array2 = userActions.Text.Split(Microsoft.SharePoint.Portal.WebControls.SearchCommon.m_csdelimsST, StringSplitOptions.RemoveEmptyEntries);
			for (int j = 0; j < array2.Length; j++)
			{
				if (array2[j].StartsWith("d:", StringComparison.OrdinalIgnoreCase))
				{
					int index = Convert.ToInt32(array2[j].Substring(2), NumberFormatInfo.CurrentInfo);
					bestBetTable.Controls.RemoveAt(index);
				}
				else if (array2[j].StartsWith("m:", StringComparison.OrdinalIgnoreCase))
				{
					string[] array3 = array2[j].Substring(2).Split(delimsMove);
					int index2 = Convert.ToInt32(array3[0], NumberFormatInfo.CurrentInfo);
					int index3 = Convert.ToInt32(array3[1], NumberFormatInfo.CurrentInfo);
					Control child = bestBetTable.Controls[index2];
					bestBetTable.Controls.RemoveAt(index2);
					bestBetTable.Controls.AddAt(index3, child);
				}
			}
		}
		UpdateDropDowns();
		UpdateRemoveLinks();
	}

	private void Page_Init(object sender, EventArgs e)
	{
		try
		{
			string url;
			using (SPWeb sPWeb = SPContext.Current.Web)
			{
				url = sPWeb.Url;
			}
			specialTermManager = new Keywords((SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current), new Uri(url));
			using SPWeb sPWeb2 = SPContext.GetContext(HttpContext.Current).Web;
			timeZone = sPWeb2.RegionalSettings.TimeZone;
		}
		catch (UnauthorizedAccessException ex)
		{
			SPUtility.HandleAccessDenied(ex);
			return;
		}
		if (Page.Request.QueryString["k"] != null)
		{
			editTerm = Page.Request.QueryString["k"];
			keyword.Text = editTerm;
		}
		SPRegionalSettings regionalSettings = SPContext.GetContext(HttpContext.Current).RegionalSettings;
		InitializeCalendarControl(startDate, regionalSettings);
		InitializeCalendarControl(endDate, regionalSettings);
		InitializeCalendarControl(reviewDate, regionalSettings);
		string text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Description_Error_Text);
		if (!string.IsNullOrEmpty(text))
		{
			keywordDefinitionError.ErrorMessage = string.Format(CultureInfo.InvariantCulture, text, new object[1] { Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.MaxCharactersInDescription });
			keywordDefinitionError.ValidationExpression = "(.|\\n){0," + Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.MaxCharactersInDescription.ToString(CultureInfo.InvariantCulture) + "}";
		}
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			return;
		}
		if (editTerm == null)
		{
			Keyword keyword = null;
			bool flag = true;
			try
			{
				string url;
				using (SPWeb sPWeb = SPContext.Current.Web)
				{
					url = sPWeb.Url;
				}
				Keywords keywords = new Keywords(SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current) as SearchServiceApplicationProxy, new Uri(url));
				DateTime selectedDate = startDate.SelectedDate;
				string term = nameTextBox.Text.Trim();
				keyword = keywords.AllKeywords.Create(term, selectedDate);
				keyword.parent = keywords;
				flag = MakeSynonyms(keyword, rollBackOnFail: false);
			}
			catch (Exception ex)
			{
				Microsoft.Office.Server.Search.Internal.UI.SpecialTermUtil.HandleGenericException(ex, keywordError);
				flag = false;
			}
			if (!flag)
			{
				keyword?.Delete();
				return;
			}
		}
		else
		{
			Keyword st = specialTermManager.AllKeywords[editTerm];
			if (!MakeSynonyms(st, rollBackOnFail: true))
			{
				return;
			}
		}
		SPUtility.Redirect("ListKeywords.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
	}

	protected void OnClickHidden(object sender, EventArgs e)
	{
		valName.IsValid = true;
	}

	private bool MakeSynonyms(Keyword st, bool rollBackOnFail)
	{
		bool flag = true;
		StringBuilder stringBuilder = new StringBuilder();
		StringBuilder stringBuilder2 = new StringBuilder();
		try
		{
			ArrayList arrayList = new ArrayList(st.Synonyms.Count);
			foreach (Synonym synonym in st.Synonyms)
			{
				string term = synonym.Term;
				arrayList.Add(synonym);
				stringBuilder.Append(";");
				stringBuilder.Append(term);
			}
			for (int i = 0; i < arrayList.Count; i++)
			{
				((Synonym)arrayList[i]).Delete();
			}
			if (!string.IsNullOrEmpty(synTextBox.Text))
			{
				string[] array = synTextBox.Text.Split(Microsoft.SharePoint.Portal.WebControls.SearchCommon.m_csdelimsST, StringSplitOptions.RemoveEmptyEntries);
				foreach (string text in array)
				{
					st.Synonyms.Create(text.Trim());
					stringBuilder2.Append(";");
					stringBuilder2.Append(text.Trim());
				}
			}
			flag = UpdateSpecialTerm(st, rollBackOnFail);
			if (!flag && rollBackOnFail)
			{
				RollBackSynonyms(st, stringBuilder2.ToString(), stringBuilder.ToString());
			}
		}
		catch (ArgumentOutOfRangeException)
		{
			if (rollBackOnFail)
			{
				RollBackSynonyms(st, stringBuilder2.ToString(), stringBuilder.ToString());
			}
			synonymsError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Synonym_Error_Text);
			synonymsError.IsValid = false;
			return false;
		}
		catch (Exception ex2)
		{
			if (rollBackOnFail)
			{
				RollBackSynonyms(st, stringBuilder2.ToString(), stringBuilder.ToString());
			}
			Microsoft.Office.Server.Search.Internal.UI.SpecialTermUtil.HandleGenericException(ex2, synonymsError);
			return false;
		}
		return flag;
	}

	private bool UpdateSpecialTerm(Keyword st, bool rollBackOnFail)
	{
		bool flag = true;
		string term = st.Term;
		string definition = st.Definition;
		string contact = st.Contact;
		DateTime rbStartDate = st.StartDate;
		DateTime rbEndDate = st.EndDate;
		DateTime rbReviewDate = st.ReviewDate;
		try
		{
			st.Term = nameTextBox.Text.Trim();
			if (!string.IsNullOrEmpty(definitionTextBox.Text) && !definitionTextBox.Text.Equals("<div></div>", StringComparison.OrdinalIgnoreCase))
			{
				st.Definition = SafeHtmlWrapper.MakeSafe(definitionTextBox.Text);
			}
			else
			{
				st.Definition = string.Empty;
			}
			if (userPicker != null)
			{
				userPicker.Validate();
				foreach (PickerEntity resolvedEntity in userPicker.ResolvedEntities)
				{
					st.Contact = resolvedEntity.DisplayText;
				}
			}
			if (!startDate.IsDateEmpty)
			{
				st.startDate = startDate.SelectedDate;
			}
			else
			{
				st.StartDate = DateTime.Now;
			}
			if (!endDate.IsDateEmpty)
			{
				st.EndDate = endDate.SelectedDate;
			}
			else
			{
				st.EndDate = DateTime.MaxValue;
			}
			if (!reviewDate.IsDateEmpty)
			{
				st.reviewDate = reviewDate.SelectedDate;
			}
			else
			{
				st.reviewDate = DateTime.MaxValue;
			}
			st.Update();
			flag = AddBestBets(st, rollBackOnFail);
			if (!flag && rollBackOnFail)
			{
				RollBackKeyword(st, term, definition, contact, rbStartDate, rbEndDate, rbReviewDate);
			}
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Internal.UI.SpecialTermUtil.HandleGenericException(ex, keywordError);
			return false;
		}
		return flag;
	}

	private bool AddBestBets(Keyword st, bool rollBackOnFailure)
	{
		bool result = true;
		ArrayList arrayList = new ArrayList();
		ArrayList arrayList2 = new ArrayList();
		try
		{
			PrepareBestBetsTable();
			if (!string.IsNullOrEmpty(deletedBestBets.Text))
			{
				string[] array = deletedBestBets.Text.Split(Microsoft.SharePoint.Portal.WebControls.SearchCommon.m_csdelimsST, StringSplitOptions.RemoveEmptyEntries);
				Microsoft.Office.Server.Search.Internal.UI.BestBetStorage bestBetStorage = default(Microsoft.Office.Server.Search.Internal.UI.BestBetStorage);
				foreach (string uriString in array)
				{
					BestBet bestBet = st.BestBets[new Uri(uriString)];
					st.BestBets.Remove(bestBet);
					bestBetStorage.Title = bestBet.Title;
					bestBetStorage.Description = bestBet.Description;
					bestBetStorage.URL = bestBet.Url;
					arrayList.Add(bestBetStorage);
				}
			}
			StringCollection stringCollection = new StringCollection();
			if (!string.IsNullOrEmpty(removedBestBets.Text))
			{
				string[] array2 = removedBestBets.Text.Split(Microsoft.SharePoint.Portal.WebControls.SearchCommon.m_csdelimsST, StringSplitOptions.RemoveEmptyEntries);
				foreach (string value in array2)
				{
					stringCollection.Add(value);
				}
			}
			if (!string.IsNullOrEmpty(this.bestBet.Text))
			{
				string[] array3 = this.bestBet.Text.Split(Microsoft.SharePoint.Portal.WebControls.SearchCommon.m_csdelimsST);
				Microsoft.Office.Server.Search.Internal.UI.BestBetStorage bestBetStorage2 = default(Microsoft.Office.Server.Search.Internal.UI.BestBetStorage);
				for (int k = 0; k + 2 < array3.Length; k += 3)
				{
					if (!stringCollection.Contains(HttpUtility.UrlDecode(array3[k])))
					{
						string title = HttpUtility.UrlDecode(array3[k + 1]);
						string uriString2 = HttpUtility.UrlDecode(array3[k]);
						string description = HttpUtility.UrlDecode(array3[k + 2]);
						BestBet bestBet2 = st.BestBets.Create(title, description, new Uri(uriString2));
						bestBetStorage2.Title = bestBet2.Title;
						bestBetStorage2.Description = bestBet2.Description;
						bestBetStorage2.URL = bestBet2.Url;
						arrayList2.Add(bestBetStorage2);
					}
				}
			}
			UpdateBestBetsOrder(st);
			return result;
		}
		catch (Exception ex)
		{
			if (rollBackOnFailure)
			{
				RollBackBestBets(st, arrayList2, arrayList);
			}
			Microsoft.Office.Server.Search.Internal.UI.SpecialTermUtil.HandleGenericException(ex, bestBetsError);
			return false;
		}
	}

	private void RollBackSynonyms(Keyword st, string rollBackAddedTerms, string rollBackDeletedTerms)
	{
		try
		{
			if (rollBackAddedTerms != null)
			{
				SynonymCollection synonyms = st.Synonyms;
				string[] array = rollBackAddedTerms.Split(Microsoft.SharePoint.Portal.WebControls.SearchCommon.m_csdelimsST, StringSplitOptions.RemoveEmptyEntries);
				foreach (string term in array)
				{
					Synonym synonym = synonyms[term];
					synonym.Delete();
				}
			}
			if (rollBackDeletedTerms != null)
			{
				string[] array2 = rollBackDeletedTerms.Split(Microsoft.SharePoint.Portal.WebControls.SearchCommon.m_csdelimsST, StringSplitOptions.RemoveEmptyEntries);
				foreach (string text in array2)
				{
					st.Synonyms.Create(text.Trim());
				}
			}
		}
		catch (Exception ex)
		{
			HandleGenericRollBackException(ex, pageLevelError);
		}
	}

	private static void HandleGenericRollBackException(Exception ex, PageLevelError pageLevelError)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ClassifyException<SqlException>(ex))
		{
			HandleSpecificRollbackException(ex, pageLevelError, "Rollback failed: " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ProfileAdmin_GeneralError_Text));
		}
		else if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ClassifyException<ArgumentException>(ex))
		{
			HandleSpecificRollbackException(ex, pageLevelError, "Rollback failed: " + ex.Message);
		}
		else
		{
			HandleSpecificRollbackException(ex, pageLevelError, "Rollback failed: " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddFederatedLocation_GenericError_Text));
		}
	}

	private static void HandleSpecificRollbackException(Exception ex, PageLevelError pageLevelError, string errorMessage)
	{
		ULS.SendExceptionTag(1679489u, ULSCat.msoulscat_SEARCH_Admin, ex, "SpecialTermPage::HandleSpecificRollbackException(ex = {0})", ex.ToString());
		pageLevelError.ErrorText = errorMessage;
	}

	private void RollBackKeyword(Keyword st, string rbKeyword, string rbDefinition, string rbContact, DateTime rbStartDate, DateTime rbEndDate, DateTime rbReviewDate)
	{
		try
		{
			st.Term = rbKeyword;
			st.Definition = rbDefinition;
			st.Contact = rbContact;
			st.StartDate = rbStartDate;
			st.EndDate = rbEndDate;
			st.ReviewDate = rbReviewDate;
			st.Update();
		}
		catch (Exception ex)
		{
			HandleGenericRollBackException(ex, pageLevelError);
		}
	}

	private void RollBackBestBets(Keyword st, ArrayList rbAddedBB, ArrayList rbDeletedBB)
	{
		try
		{
			if (rbAddedBB.Count > 0)
			{
				BestBetCollection bestBets = st.BestBets;
				foreach (Microsoft.Office.Server.Search.Internal.UI.BestBetStorage item in rbAddedBB)
				{
					BestBet bestBet = bestBets[item.URL];
					bestBets.Remove(bestBet);
				}
			}
			foreach (Microsoft.Office.Server.Search.Internal.UI.BestBetStorage item2 in rbDeletedBB)
			{
				BestBetCollection bestBets2 = st.BestBets;
				bestBets2.Create(item2.Title, item2.Description, item2.URL);
			}
		}
		catch (Exception ex)
		{
			HandleGenericRollBackException(ex, pageLevelError);
		}
	}

	private void UpdateBestBetsOrder(Keyword st)
	{
		int num = 0;
		BestBetCollection bestBets = st.BestBets;
		foreach (Control control3 in bestBetTable.Controls)
		{
			if (num == 0)
			{
				num++;
				continue;
			}
			Control control2 = control3.Controls[3];
			DropDownList dropDownList = (DropDownList)control2.Controls[1];
			HtmlInputHidden htmlInputHidden = (HtmlInputHidden)control2.Controls[0];
			BestBet bb = bestBets[new Uri(htmlInputHidden.Value)];
			bestBets.SetPosition(bb, dropDownList.SelectedIndex + 1);
			num++;
		}
	}

	private static InputFormLabel createTitleLabel(LocStringId? locId, ControlCollection container)
	{
		InputFormLabel inputFormLabel = new InputFormLabel();
		if (locId.HasValue)
		{
			inputFormLabel.LabelTextLocId = locId.Value;
		}
		else
		{
			inputFormLabel.LabelText = string.Empty;
		}
		container.Add(inputFormLabel);
		return inputFormLabel;
	}

	private static InputFormTableData createBestBetTableHeaderCell(ControlCollection container, LocStringId? locId)
	{
		InputFormTableData inputFormTableData = new InputFormTableData();
		inputFormTableData.EnableViewState = false;
		container.Add(inputFormTableData);
		createTitleLabel(locId, inputFormTableData.Controls);
		return inputFormTableData;
	}

	private void AddHeaderToBestBetTable()
	{
		InputFormTableRow inputFormTableRow = new InputFormTableRow();
		bestBetTable.Controls.Add(inputFormTableRow);
		createBestBetTableHeaderCell(inputFormTableRow.Controls, LocStringId.AddSpecialTerm_TitleColumn_Text);
		createBestBetTableHeaderCell(inputFormTableRow.Controls, null);
		createBestBetTableHeaderCell(inputFormTableRow.Controls, null);
		createBestBetTableHeaderCell(inputFormTableRow.Controls, LocStringId.AddSpecialTerm_OrderColumn_Text);
	}

	private static InputFormTableData createBestBetTableCell(ControlCollection container)
	{
		InputFormTableData inputFormTableData = new InputFormTableData();
		inputFormTableData.EnableViewState = false;
		container.Add(inputFormTableData);
		return inputFormTableData;
	}

	private void AddRowToBestTable(string bbTitle, string bbUrl, string rowNumber, int totalRows, bool inSystem)
	{
		InputFormTableRow inputFormTableRow = new InputFormTableRow();
		inputFormTableRow.EnableViewState = false;
		bestBetTable.Controls.Add(inputFormTableRow);
		InputFormTableData inputFormTableData = createBestBetTableCell(inputFormTableRow.Controls);
		InputFormTableData inputFormTableData2 = createBestBetTableCell(inputFormTableRow.Controls);
		InputFormTableData inputFormTableData3 = createBestBetTableCell(inputFormTableRow.Controls);
		InputFormTableData inputFormTableData4 = createBestBetTableCell(inputFormTableRow.Controls);
		InputFormLabel inputFormLabel = new InputFormLabel();
		inputFormLabel.EnableViewState = false;
		if (string.IsNullOrEmpty(bbTitle))
		{
			BestBetCollection allBestBets = specialTermManager.GetAllBestBets();
			inputFormLabel.LabelText = allBestBets[new Uri(bbUrl)].Title;
		}
		else
		{
			inputFormLabel.LabelText = bbTitle;
		}
		inputFormTableData.Controls.Add(inputFormLabel);
		HyperLinkLoc hyperLinkLoc = new HyperLinkLoc();
		hyperLinkLoc.EnableViewState = false;
		hyperLinkLoc.AllowScriptInUrl = true;
		if (inSystem)
		{
			hyperLinkLoc.NavigateUrl = string.Format(CultureInfo.CurrentCulture, "javascript:DeleteBestBet('{0}','{1}')", new object[2]
			{
				SPHttpUtility.EcmaScriptStringLiteralEncode(bbUrl),
				SPHttpUtility.EcmaScriptStringLiteralEncode(rowNumber)
			});
		}
		else
		{
			hyperLinkLoc.NavigateUrl = string.Format(CultureInfo.CurrentCulture, "javascript:RemoveBestBet('{0}','{1}')", new object[2]
			{
				SPHttpUtility.EcmaScriptStringLiteralEncode(bbUrl),
				SPHttpUtility.EcmaScriptStringLiteralEncode(rowNumber)
			});
		}
		hyperLinkLoc.ID = "removeBB" + rowNumber;
		hyperLinkLoc.TextLocId = LocStringId.AddSpecialTerm_Remove_Text;
		inputFormTableData2.Controls.Add(hyperLinkLoc);
		if (inSystem || string.IsNullOrEmpty(bbTitle))
		{
			HyperLinkLoc hyperLinkLoc2 = new HyperLinkLoc();
			hyperLinkLoc2.EnableViewState = false;
			hyperLinkLoc2.ID = "editBB" + rowNumber;
			hyperLinkLoc2.NavigateUrl = "#BestBet";
			hyperLinkLoc2.ClientOnClickScript = "OpenBestBet('" + SPHttpUtility.EcmaScriptStringLiteralEncode(bbUrl) + "'); return false;";
			hyperLinkLoc2.TextLocId = LocStringId.SearchAdminAction_Edit_Label;
			inputFormTableData3.Controls.Add(hyperLinkLoc2);
		}
		HtmlInputHidden htmlInputHidden = new HtmlInputHidden();
		htmlInputHidden.EnableViewState = false;
		htmlInputHidden.Value = bbUrl;
		inputFormTableData4.Controls.Add(htmlInputHidden);
		DropDownList dropDownList = new DropDownList();
		dropDownList.EnableViewState = false;
		dropDownList.ID = "OrderDD" + rowNumber;
		inputFormTableData4.Controls.Add(dropDownList);
		string format = "ChangeOrder('{0}')";
		dropDownList.Attributes.Add("onchange", string.Format(CultureInfo.CurrentCulture, format, new object[1] { dropDownList.ClientID }));
	}

	private void UpdateRemoveLinks()
	{
		_ = bestBetTable.Controls.Count;
		int num = 0;
		foreach (Control control3 in bestBetTable.Controls)
		{
			if (num == 0)
			{
				num++;
				continue;
			}
			Control control2 = control3.Controls[1];
			HyperLinkLoc hyperLinkLoc = (HyperLinkLoc)control2.Controls[0];
			string navigateUrl = hyperLinkLoc.NavigateUrl;
			string text = navigateUrl.Substring(0, navigateUrl.IndexOf(",", StringComparison.OrdinalIgnoreCase) + 1);
			hyperLinkLoc.NavigateUrl = string.Format(CultureInfo.CurrentCulture, "{0}'{1}')", new object[2]
			{
				text,
				Convert.ToString(num, NumberFormatInfo.CurrentInfo)
			});
			num++;
		}
	}

	private void UpdateDropDowns()
	{
		int num = bestBetTable.Controls.Count - 1;
		int num2 = 0;
		foreach (Control control3 in bestBetTable.Controls)
		{
			if (num2 == 0)
			{
				num2++;
				continue;
			}
			Control control2 = control3.Controls[3];
			DropDownList dropDownList = (DropDownList)control2.Controls[1];
			dropDownList.Items.Clear();
			for (int i = 0; i < num; i++)
			{
				string text = Convert.ToString(i + 1, NumberFormatInfo.CurrentInfo);
				dropDownList.Items.Add(new ListItem(text, Convert.ToString(num2, NumberFormatInfo.CurrentInfo)));
			}
			dropDownList.SelectedIndex = num2 - 1;
			num2++;
		}
	}

	private void RegisterScripts()
	{
		string script = "\r\n                <script type='text/javascript'>  \r\n                    function ChangeOrder(ddId)\r\n                    {\r\n                        var d_cs = document.forms[0].elements[ddId];    \r\n                        document.forms[0].elements['" + userActions.ClientID + "'].value += 'm:' + d_cs.options[d_cs.selectedIndex].value +',';\r\n                        document.forms[0].elements['" + userActions.ClientID + "'].value +=  d_cs.options[d_cs.selectedIndex].text +';';\r\n                        document.forms[0].elements['" + cmdHidden.ClientID + "'].click();\r\n                    }       \r\n                    \r\n                    function addQueryParametersToUrl(url, parameterNames, parameterValues)\r\n                    {\r\n                        var queryString = '';\r\n\r\n                        for (var i=0; i < parameterNames.length; i++)\r\n                        {\r\n                            if (parameterValues[i] && parameterValues[i] != '')\r\n                            {\r\n                                //adds a & before each parameter, except for the first one\r\n                                //url = http://example/?par0=value0&par1=value1&par2=value2\r\n                                if(queryString != '')\r\n                                {\r\n                                    queryString += '&';\r\n                                }\r\n                                \r\n                                queryString += parameterNames[i] + '=' + parameterValues[i];\r\n                            }\r\n                        }\r\n                        return url + ((queryString != '') ? ('?' + queryString) : '') ;\r\n                    }\r\n\r\n                    function OpenBestBet(bestBetUrl)\r\n                    {\r\n                        // make up the url to send to the BestBet page\r\n                        bestBetUrl = bestBetUrl?escapeProperly(bestBetUrl):bestBetUrl;\r\n                        var addedBestBets = document.forms[0].elements['" + bestBet.ClientID + "'].value ;\r\n                        var keyword = escapeProperly(document.forms[0].elements['" + keyword.ClientID + "'].value);\r\n                        var gotoUrl = \r\n                            addQueryParametersToUrl('BestBet.aspx',['" + BestBetPage.BestBetUrlQueryParameter + "','" + BestBetPage.KeywordQueryParamenter + "','" + BestBetPage.PendingAddedBestBetsQueryParamenter + "'],[bestBetUrl,keyword,addedBestBets]);\r\n                        \r\n                        var dialogOptions = {width:500, height:450};\r\n                        SP.SOD.executeFunc('sp.ui.dialog.js', 'SP.UI.ModalDialog.showModalDialog', function() { SP.UI.ModalDialog.commonModalDialogOpen(gotoUrl,dialogOptions,AddBestBetCallback,[addedBestBets]); });\r\n                    }\r\n\r\n                    function AddBestBetCallback(dialogResult,returnValue)\r\n                    {          \r\n                        if (dialogResult === 1) //Ok was clicked on the dialog \r\n                        {\r\n                            // if new best bets were added       \r\n                            if(returnValue)\r\n                            {\r\n                                document.forms[0].elements['" + bestBet.ClientID + "'].value += returnValue[0] ;\r\n                            }\r\n                            document.forms[0].elements['" + cmdHidden.ClientID + "'].click();\r\n                        }\r\n                    } \r\n                </script>\r\n            ";
		base.ClientScript.RegisterClientScriptBlock(GetType(), "__SpecialTermScripts__", script);
	}

	private static void InitializeCalendarControl(DateTimeControl dateTime, SPRegionalSettings regionalSettings)
	{
		dateTime.Visible = true;
		dateTime.LocaleId = (int)regionalSettings.LocaleId;
		dateTime.TimeZoneID = regionalSettings.TimeZone.ID;
		dateTime.UseTimeZoneAdjustment = true;
		dateTime.HijriAdjustment = regionalSettings.AdjustHijriDays;
		dateTime.HoursMode24 = regionalSettings.Time24;
		dateTime.Calendar = (SPCalendarType)regionalSettings.CalendarType;
	}
}
