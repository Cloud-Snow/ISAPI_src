using System;
using System.Data;
using System.Globalization;
using System.Security;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class TenantAdminManageDeployment : LayoutsPageBase
{
	protected const string UrlColumnName = "Url";

	protected const string SelectedColumnName = "Selected";

	protected const string IdColumnName = "Id";

	private const string SitesTableName = "Sites";

	protected const string Separator = ";";

	protected SPGridView sitesGridView;

	protected HtmlInputHidden hiddenSiteSelections;

	protected CustomValidator validator;

	protected Button topOkButton;

	protected Button topCancelButton;

	protected Button bottomOkButton;

	protected Button bottomCancelButton;

	public TenantAdminManageDeployment()
	{
		base.RightsCheckMode = RightsCheckModes.OnPreInit;
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SPAdministrationSiteType administrationSiteType = SPContext.Current.Site.AdministrationSiteType;
		if (SPAdministrationSiteType.TenantAdministration != administrationSiteType)
		{
			throw new SPException(Resources.GetFormattedString("NonTenantAdministrationSite"));
		}
		SPFeature sPFeature = null;
		sPFeature = SPContext.Current.Web.Features[FeatureIds.TenantAdminDeploymentLinks];
		if (sPFeature == null)
		{
			throw new SPException(Resources.GetFormattedString("TATenantAdminFeatureNotActivated", Resources.GetString("TATenantAdminDeploymentLinksFeatureTitle")));
		}
		base.Response.Cache.SetCacheability(HttpCacheability.NoCache);
		if (!Page.IsPostBack)
		{
			if (!ValidateSubscription())
			{
				DisableControls();
			}
			PopulateGridView();
		}
	}

	protected void OkButton_Click(object sender, EventArgs e)
	{
		if (!SPUtility.ValidateFormDigest() || !Page.IsPostBack)
		{
			throw new SecurityException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		if (ValidateSubscription())
		{
			TenantAdminContentDeploymentUtils.SetSitesWithEnabledContentDeployment(SPContext.Current.SiteSubscription, hiddenSiteSelections.Value);
			SPUtility.Redirect(SPContext.Current.Web.Url, SPRedirectFlags.Default, Context);
		}
	}

	protected void CancelButton_Click(object sender, EventArgs e)
	{
		SPUtility.Redirect(SPContext.Current.Web.Url, SPRedirectFlags.Default, Context);
	}

	private bool ValidateSubscription()
	{
		if (validator.IsValid)
		{
			if (SPContext.Current.SiteSubscription == null)
			{
				validator.ErrorMessage = Resources.GetString("TASubscriptionNotAvailable");
				validator.IsValid = false;
			}
			else if (SPSiteSubscriptionSettingsManager.Local == null)
			{
				validator.ErrorMessage = Resources.GetString("TASubscriptionSettingsServiceNotAvailable");
				validator.IsValid = false;
			}
			else
			{
				validator.ErrorMessage = null;
				validator.IsValid = true;
			}
		}
		return validator.IsValid;
	}

	private void PopulateGridView()
	{
		DataTable dataTable = new DataTable("Sites");
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add("Selected", typeof(bool));
		dataTable.Columns.Add("Url", typeof(string));
		dataTable.Columns.Add("Id", typeof(string));
		bool flag = false;
		string empty = string.Empty;
		SPSiteSubscription siteSubscription = SPContext.Current.SiteSubscription;
		StringBuilder stringBuilder = new StringBuilder();
		if (siteSubscription != null)
		{
			string sitesWithEnabledContentDeployment = TenantAdminContentDeploymentUtils.GetSitesWithEnabledContentDeployment(SPServiceContext.Current);
			foreach (SPSite site in siteSubscription.Sites)
			{
				try
				{
					flag = TenantAdminContentDeploymentUtils.IsContentDeploymentEnabledForSite(site, sitesWithEnabledContentDeployment);
					empty = TenantAdminContentDeploymentUtils.GetSiteId(site);
					DataRow dataRow = dataTable.NewRow();
					dataRow["Selected"] = flag;
					dataRow["Url"] = site.Url;
					dataRow["Id"] = empty;
					dataTable.Rows.Add(dataRow);
					if (flag)
					{
						stringBuilder.AppendFormat("{0}{1}", empty, ";");
					}
				}
				finally
				{
					site.Dispose();
				}
			}
		}
		hiddenSiteSelections.Value = stringBuilder.ToString();
		sitesGridView.DataSource = dataTable;
		sitesGridView.DataBind();
	}

	private void DisableControls()
	{
		sitesGridView.Enabled = false;
		topOkButton.Enabled = false;
		bottomOkButton.Enabled = false;
	}
}
