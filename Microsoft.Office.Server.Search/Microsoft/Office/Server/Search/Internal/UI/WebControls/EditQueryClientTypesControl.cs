using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.Query.Pipeline;
using Microsoft.Office.Server.Search.Query.Throttling;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditQueryClientTypesControl : UserControl
{
	internal const string LEVEL_PARAM_NAME = "level";

	internal const string CLIENT_TYPE_ID_PARAM_NAME = "clienttypeid";

	protected Label pageLevelError;

	protected Button bottomOkayButton;

	protected InputFormTextBox clientTypeNameTextBox;

	protected InputFormCustomValidator clientTypeNameValidator;

	protected DropDownList throttlingTiersDropDownList;

	protected InputFormTextBox hiddenClientTypeIdTextBox;

	private QueryClientTypeManager _manager;

	internal SearchObjectOwner Owner { get; set; }

	internal ISearchServiceApplication SearchApp { get; set; }

	private QueryClientTypeManager Manager
	{
		get
		{
			if (_manager == null)
			{
				if (Owner == null)
				{
					throw new InvalidOperationException("Owner property is not set to a valid SearchObjectOwner.");
				}
				if (Owner.Level == SearchObjectLevel.Ssa)
				{
					_manager = new QueryClientTypeManager(SearchApp as SearchServiceApplication);
				}
				else
				{
					_manager = new QueryClientTypeManager(SearchApp as SearchServiceApplicationProxy);
				}
			}
			return _manager;
		}
	}

	private QueryClientTypeMapping QueryClientTypeMapping { get; set; }

	private bool IsEditPage { get; set; }

	protected override void OnLoad(EventArgs eventArgs)
	{
		base.OnLoad(eventArgs);
		pageLevelError.Visible = false;
		pageLevelError.Text = SPHttpUtility.HtmlEncode(string.Empty);
		clientTypeNameValidator.IsValid = true;
		string s = base.Request.QueryString["clienttypeid"];
		if (int.TryParse(s, out var result))
		{
			IsEditPage = true;
			QueryClientTypeMapping = Manager.GetQueryClientTypeMapping(result, Owner);
		}
		else
		{
			IsEditPage = false;
		}
		if (!base.IsPostBack)
		{
			clientTypeNameTextBox.Focus();
			LoadPageContents();
		}
	}

	protected void OnOkay(object sender, EventArgs eventArgs)
	{
		if (Page.IsValid && TrySave())
		{
			RedirectToManagePage();
		}
	}

	protected void OnCancel(object sender, EventArgs eventArgs)
	{
		RedirectToManagePage();
	}

	private void LoadPageContents()
	{
		if (IsEditPage && QueryClientTypeMapping != null)
		{
			hiddenClientTypeIdTextBox.Text = SPHttpUtility.NoEncode(QueryClientTypeMapping.ClientTypeId.ToString());
			clientTypeNameTextBox.Text = SPHttpUtility.NoEncode(QueryClientTypeMapping.ClientType);
			if (QueryClientTypeMapping.IsRestricted)
			{
				clientTypeNameTextBox.Enabled = false;
			}
			throttlingTiersDropDownList.SelectedValue = QueryClientTypeMapping.ThrottlingTier.ToString();
		}
	}

	private bool TrySave()
	{
		if (Page.IsValid)
		{
			try
			{
				string text = clientTypeNameTextBox.Text;
				string selectedValue = throttlingTiersDropDownList.SelectedValue;
				QueryThrottlingTier queryThrottlingTier = (QueryThrottlingTier)Enum.Parse(typeof(QueryThrottlingTier), selectedValue, ignoreCase: true);
				if (IsEditPage)
				{
					int clientTypeId = int.Parse(hiddenClientTypeIdTextBox.Text);
					QueryClientTypeMapping = Manager.GetQueryClientTypeMapping(clientTypeId, Owner);
					if (!QueryClientTypeMapping.IsRestricted)
					{
						QueryClientTypeMapping.ClientType = text;
					}
					QueryClientTypeMapping.ThrottlingTier = queryThrottlingTier;
				}
				else
				{
					QueryClientTypeMapping = new QueryClientTypeMapping(text, queryThrottlingTier, Owner);
				}
				if (QueryClientTypeMapping != null)
				{
					Manager.CommitQueryClientTypeMapping(QueryClientTypeMapping);
					return true;
				}
			}
			catch (UnauthorizedAccessException ex)
			{
				pageLevelError.Visible = true;
				pageLevelError.Text = SPHttpUtility.HtmlEncode(ex.Message);
			}
			catch (SearchObjectDuplicateNameException)
			{
				clientTypeNameValidator.IsValid = false;
				clientTypeNameValidator.ErrorMessage = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryClientTypes_ClientTypeName_DuplicateException));
			}
		}
		return false;
	}

	private void RedirectToManagePage()
	{
		string empty = string.Empty;
		if (Owner.Level == SearchObjectLevel.Ssa)
		{
			empty = SearchApplicationAdminPageBase.FormatPageUrl("ManageQueryClientTypesSSA.aspx", SearchApp as SearchServiceApplication);
			empty = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.AppendQueryStringParameterToUrl(empty, "level", Owner.Level.ToString());
			SPUtility.Redirect(empty, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
		else
		{
			empty = "searchadmin/ManageQueryClientTypes.aspx";
			empty = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.AppendQueryStringParameterToUrl(empty, "level", Owner.Level.ToString());
			SPUtility.Redirect(empty, SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
		}
	}
}
