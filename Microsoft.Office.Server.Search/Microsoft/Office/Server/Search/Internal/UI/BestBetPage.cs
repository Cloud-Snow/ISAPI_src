using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class BestBetPage : SearchAdminPageBase
{
	internal static string KeywordQueryParamenter = "k";

	internal static string PendingAddedBestBetsQueryParamenter = "a";

	internal static string BestBetUrlQueryParameter = "u";

	protected PageLevelError pageLevelError;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormSection chooseForm;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton newBestBet;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton existingBestBet;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox urlTextBox;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox titleTextBox;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox descriptionTextBox;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator urlError;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox filterTextBox;

	protected InputFormListBox lstBestBets;

	protected InputFormDynamicSection AddBestBet;

	protected InputFormDynamicSection SelectExistingBestBet;

	private Keywords specialTermManager;

	private ArrayList addedBestBets;

	protected TextBoxLoc bestBets;

	protected PageHeadTags pageTitle;

	private string editUrl;

	private string editTerm;

	private BestBet editBB;

	private void Page_PreRender(object sender, EventArgs e)
	{
		if (!base.IsPostBack)
		{
			if (editUrl != null)
			{
				pageTitle.TitleLocId = LocStringId.EditBestBet_PageTitle_Text;
				chooseForm.Visible = false;
				newBestBet.Style.Add("display", "none");
				existingBestBet.Style.Add("display", "none");
				descriptionTextBox.Rows = 9;
				urlTextBox.Text = editBB.Url.ToString();
				titleTextBox.Text = editBB.Title;
				descriptionTextBox.Text = editBB.Description;
			}
			else
			{
				pageTitle.TitleLocId = LocStringId.AddBestBet_PageTitle_Text;
			}
		}
	}

	private void Page_Init(object sender, EventArgs e)
	{
		try
		{
			string uriString = SPControl.GetContextSite(Context).MakeFullUrl(HttpContext.Current.Request.RawUrl);
			specialTermManager = new Keywords((SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current), new Uri(uriString));
			addedBestBets = new ArrayList();
		}
		catch (UnauthorizedAccessException ex)
		{
			SPUtility.HandleAccessDenied(ex);
			return;
		}
		if (Page.Request.QueryString[PendingAddedBestBetsQueryParamenter] != null)
		{
			bestBets.Text = Page.Request.QueryString[PendingAddedBestBetsQueryParamenter];
		}
		if (Page.Request.QueryString[KeywordQueryParamenter] != null)
		{
			editTerm = Page.Request.QueryString[KeywordQueryParamenter];
		}
		if (Page.Request.QueryString[BestBetUrlQueryParameter] != null)
		{
			editUrl = Page.Request.QueryString[BestBetUrlQueryParameter];
			Uri url = new Uri(editUrl);
			BestBetCollection allBestBets = specialTermManager.GetAllBestBets();
			editBB = allBestBets[url];
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		string text = bestBets.Text;
		string[] array = text.Split(Microsoft.SharePoint.Portal.WebControls.SearchCommon.m_csdelimsST);
		for (int i = 0; i + 2 < array.Length; i += 3)
		{
			if (Uri.TryCreate(array[i], UriKind.RelativeOrAbsolute, out var result))
			{
				addedBestBets.Add(result);
			}
		}
		if (!Page.IsPostBack && editUrl == null)
		{
			lstBestBets.Items.Clear();
			Keyword keyword = null;
			if (!string.IsNullOrEmpty(editTerm))
			{
				keyword = specialTermManager.AllKeywords[editTerm];
			}
			BestBetCollection allBestBets = specialTermManager.GetAllBestBets();
			foreach (BestBet item2 in allBestBets)
			{
				bool flag = true;
				if (keyword != null && keyword.BestBets.bestBets.ContainsKey(item2.Url))
				{
					flag = false;
				}
				else if (addedBestBets.Contains(item2.Url))
				{
					flag = false;
				}
				if (flag)
				{
					ListItem item = new ListItem(string.Format(CultureInfo.CurrentCulture, "{0} ({1})", new object[2]
					{
						item2.Title,
						item2.Url.ToString()
					}), HttpUtility.UrlEncode(item2.Url.ToString()));
					lstBestBets.Items.Add(item);
				}
			}
			urlTextBox.Focus();
			if (lstBestBets.Items.Count == 0)
			{
				chooseForm.Visible = false;
				newBestBet.Style.Add("display", "none");
				existingBestBet.Style.Add("display", "none");
				descriptionTextBox.Rows = 9;
			}
		}
		base.OnLoad(e);
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			return;
		}
		string text = string.Empty;
		if (editUrl == null)
		{
			if (existingBestBet.Checked)
			{
				text = "[\"";
				foreach (ListItem item in lstBestBets.Items)
				{
					if (item.Selected)
					{
						string format = "{0};;;";
						text += SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, format, new object[1] { item.Value }));
					}
				}
				text += "\"]";
			}
			else
			{
				try
				{
					Uri uri = new Uri(urlTextBox.Text);
					BestBetCollection allBestBets = specialTermManager.GetAllBestBets();
					if (allBestBets.TryGetBestBet(uri, out var _) || addedBestBets.Contains(uri))
					{
						urlError.ErrorMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BestBet_DuplicateError);
						urlError.IsValid = false;
						return;
					}
				}
				catch (UriFormatException)
				{
					urlError.ErrorMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BestBet_InvalidUrl);
					urlError.IsValid = false;
					return;
				}
				catch (Exception ex2)
				{
					Microsoft.Office.Server.Search.Internal.UI.SpecialTermUtil.HandleGenericException(ex2, urlError);
					return;
				}
				string str = descriptionTextBox.Text.Replace("\r\n", " ");
				string format2 = "[\"{0};{1};{2};\"]";
				text = string.Format(CultureInfo.CurrentCulture, format2, new object[3]
				{
					SPHttpUtility.EcmaScriptStringLiteralEncode(HttpUtility.UrlEncode(urlTextBox.Text)),
					SPHttpUtility.EcmaScriptStringLiteralEncode(HttpUtility.UrlEncode(titleTextBox.Text)),
					SPHttpUtility.EcmaScriptStringLiteralEncode(HttpUtility.UrlEncode(str))
				});
			}
		}
		else
		{
			Uri uri2 = null;
			try
			{
				uri2 = new Uri(urlTextBox.Text);
				editBB.Url = uri2;
				editBB.Title = titleTextBox.Text;
				editBB.Description = descriptionTextBox.Text.Replace("\r\n", " ");
				editBB.Update();
			}
			catch (Exception ex3)
			{
				Microsoft.Office.Server.Search.Internal.UI.SpecialTermUtil.HandleGenericException(ex3, urlError);
				return;
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			text = "''";
		}
		base.ClientScript.RegisterStartupScript(GetType(), "__OKBUTTON__", "<script type='text/javascript'>if(null!=window.frameElement) window.frameElement.commonModalDialogClose(1, " + text + ");</script>");
	}

	protected void OnClickSearch(object sender, EventArgs e)
	{
		AddBestBet.Style = "display:none";
		SelectExistingBestBet.Style = "display:block";
		if (string.IsNullOrEmpty(filterTextBox.Text))
		{
			return;
		}
		lstBestBets.Items.Clear();
		BestBetCollection filteredBestBets = specialTermManager.GetFilteredBestBets(BestBetFilter.Both, filterTextBox.Text);
		foreach (BestBet item2 in filteredBestBets)
		{
			ListItem item = new ListItem(string.Format(CultureInfo.CurrentCulture, "{0} ({1})", new object[2]
			{
				item2.Title,
				item2.Url.ToString()
			}), HttpUtility.UrlEncode(item2.Url.ToString()));
			lstBestBets.Items.Add(item);
		}
	}
}
