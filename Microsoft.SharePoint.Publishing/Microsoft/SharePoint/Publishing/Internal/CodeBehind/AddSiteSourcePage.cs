using System;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class AddSiteSourcePage : BasePublishingPage, IAddSourcePageView
{
	private const string HttpUriSchema = "http";

	private const string HttpsUriSchema = "https";

	protected Button btnSave;

	protected SPGridViewPager pager;

	protected SPGridView addSiteSourcesGridView;

	protected InputFormTextBox manualSiteUrlInput;

	protected SPPageStatusSetter pageStatus;

	private string pageErrorMsg;

	private bool isSite = true;

	private AddSourcePageDataAccess pageDataAccess;

	protected string sourceUrl;

	public string PageErrorMsg
	{
		get
		{
			return pageErrorMsg;
		}
		set
		{
			pageErrorMsg = value;
			pageStatus.AddStatus("", value, SPPageStatusColor.Red);
		}
	}

	public bool IsSite => isSite;

	public GridViewRowCollection Rows => addSiteSourcesGridView.Rows;

	public EventHandler<GridViewRowEventArgs> SourceRowBound { get; set; }

	public string ManualSourceUrl => manualSiteUrlInput.Text;

	public int PageIndex => addSiteSourcesGridView.PageIndex;

	public int PageSize => addSiteSourcesGridView.PageSize;

	public string SearchFilter => null;

	protected override bool RequireSiteAdministrator => true;

	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		InitializeGridView();
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		sourceUrl = "ManageCatalogSources.aspx";
		isSite = true;
		pageDataAccess = new AddSourcePageDataAccess(this);
	}

	private void InitializeGridView()
	{
		addSiteSourcesGridView.RowDataBound += GridViewRowDataBound;
		ObjectDataSource objectDataSource = new ObjectDataSource();
		objectDataSource.ID = "AddSiteSourceObjectDataSource";
		objectDataSource.TypeName = "Microsoft.SharePoint.Publishing.Internal.CodeBehind.AddSourcePageDataAccess";
		objectDataSource.EnablePaging = true;
		objectDataSource.MaximumRowsParameterName = "numberOfRows";
		objectDataSource.StartRowIndexParameterName = "startRow";
		objectDataSource.SelectCountMethod = "GetCountFromCatalogDiscovery";
		objectDataSource.SelectMethod = "GetDataTableFromCatalogDiscovery";
		ObjectDataSource objectDataSource2 = objectDataSource;
		objectDataSource2.ObjectCreating += GridDataSourceObjectCreating;
		Controls.Add(objectDataSource2);
		addSiteSourcesGridView.EnableViewState = true;
		addSiteSourcesGridView.DataSourceID = objectDataSource2.ID;
	}

	private void ValidateManualSiteUrl()
	{
		string text = manualSiteUrlInput.Text;
		if (string.IsNullOrEmpty(text))
		{
			return;
		}
		text = text.Trim();
		try
		{
			Uri uri = new Uri(text);
			if (uri.Scheme != "http" && uri.Scheme != "https")
			{
				PageErrorMsg = Resources.GetString("IBCatalogDiscoveryInvalidSiteUrl");
			}
		}
		catch (UriFormatException)
		{
			PageErrorMsg = Resources.GetString("IBCatalogDiscoveryInvalidSiteUrl");
		}
	}

	private void GridViewRowDataBound(object sender, GridViewRowEventArgs e)
	{
		if (SourceRowBound != null)
		{
			SourceRowBound(sender, e);
		}
	}

	private void GridDataSourceObjectCreating(object sender, ObjectDataSourceEventArgs e)
	{
		e.ObjectInstance = pageDataAccess;
	}

	protected void BtnSaveClick(object sender, EventArgs e)
	{
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		ValidateManualSiteUrl();
		if (PageErrorMsg == null && pageDataAccess.AddSourcesToCatalogConfig())
		{
			SPUtility.Redirect(sourceUrl, SPRedirectFlags.RelativeToLayoutsPage | SPRedirectFlags.UseSource, Context);
		}
	}
}
