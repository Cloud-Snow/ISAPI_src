using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class CatalogConfiguration : BasePublishingPage
{
	private const string Modeparam = "mode";

	private const string TaxonomyTimerJobName = "UpdateHiddenListJobDefinition";

	private const string TimeStampColumnName = "TimeStamp";

	private const string FullScheduleInfoColumnName = "FullScheduleInfo";

	private const string IncrementalScheduleInfoColumnName = "IncrementalScheduleInfo";

	private const string ContinuousCrawlIntervalColumnName = "ContinuousCrawlInterval";

	private const string ContinuousCrawlStatusColumnName = "ContinuousCrawlStatus";

	private const string AnonymousStatusOn = "on";

	private const string AnonymousStatusOff = "off";

	protected SPPageStatusSetter pageStatus;

	protected InputFormSection catalogPublishSection;

	protected SPHtmlSelect pkselectCandidate;

	protected SPHtmlSelect pkselectResult;

	protected GroupedItemPicker fieldPicker;

	protected DropDownList taxonomyFieldDropdown;

	protected TaxonomyWebTaggingControl displayNavTermControl;

	protected InputFormCheckBox publishCatalog;

	protected InputFormCheckBox allowAnonymous;

	protected System.Web.UI.WebControls.Label taxonomyTimerJobSchedule;

	protected System.Web.UI.WebControls.Label taxonomyTimerLastRunTime;

	protected System.Web.UI.WebControls.Label crawlerInfo;

	protected System.Web.UI.WebControls.Label crawlingIsNotEnabledCrawlInfo;

	protected System.Web.UI.WebControls.Label fullCrawlSchedule;

	protected System.Web.UI.WebControls.Label incrementalCrawlSchedule;

	protected System.Web.UI.WebControls.Label continuousCrawlSchedule;

	protected System.Web.UI.WebControls.Label anonymousAccessState;

	protected Button anonymousChangeButton;

	protected HiddenField anonymousStatus;

	protected System.Web.UI.WebControls.Label crawlingInfoRetriveError;

	protected System.Web.UI.WebControls.Label taxonomyInfoRetriveError;

	protected Table taxonomyInfoTable;

	protected Table crawlerInfoTable;

	private SPList ctxList;

	private bool IsAddMode
	{
		get
		{
			string text = base.Request.QueryString["mode"];
			if (text != null)
			{
				return string.Compare(text, "Add", StringComparison.OrdinalIgnoreCase) == 0;
			}
			return false;
		}
	}

	private SPList ContextList
	{
		get
		{
			if (ctxList == null && !CommonUtilities.TryGetListByInternalID(base.Web, new Guid(base.Request.QueryString.GetValues("list")[0]), out ctxList))
			{
				throw new ArgumentException(Resources.GetString("ContextListMissing"));
			}
			return ctxList;
		}
	}

	protected override bool RequireSiteAdministrator => true;

	protected override SPBasePermissions RightsRequired => SPBasePermissions.ManageLists | SPBasePermissions.ManagePermissions | SPBasePermissions.ManageWeb;

	private List<CatalogTaxonomyFieldSettings> taxFields
	{
		get
		{
			if (ViewState["TaxFieldSettingsKey"] == null)
			{
				ViewState["TaxFieldSettingsKey"] = new List<CatalogTaxonomyFieldSettings>();
			}
			return ViewState["TaxFieldSettingsKey"] as List<CatalogTaxonomyFieldSettings>;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!base.IsPostBack)
		{
			if (base.Site.Features[FeatureIds.CrossSitePublishing] == null)
			{
				throw new InvalidOperationException(Resources.GetString("MissingCrossSitePublishingFeatureError"));
			}
			publishCatalog.Checked = PublishingCatalogUtility.GetIsPublishingCatalog(ContextList) || IsAddMode;
			SPUserEngagement.WriteLog("XSitePublishing_CatalogConfiguration");
			PopulateDropDowns();
			if (!publishCatalog.Checked)
			{
				SPPageContentManager.RegisterStartupScript(this, typeof(CatalogConfiguration), "DisableAnonymButton", "DisableAnonymousButton();");
				taxonomyFieldDropdown.Enabled = false;
				pkselectCandidate.Disabled = true;
			}
			if (ContextList.NoCrawl)
			{
				crawlingIsNotEnabledCrawlInfo.Visible = true;
				crawlerInfoTable.Visible = false;
				publishCatalog.Enabled = false;
				anonymousChangeButton.Enabled = false;
			}
			else
			{
				crawlingIsNotEnabledCrawlInfo.Visible = false;
				crawlerInfoTable.Visible = true;
				SetCrawlTransparencySectionState();
			}
			SetTaxonomySectionState();
			SetAnonymousSectionState();
			catalogPublishSection.Visible = !IsAddMode;
			string cancelUrl = (FinishUrl = base.Request.QueryString["Source"]);
			CancelUrl = cancelUrl;
			crawlingIsNotEnabledCrawlInfo.Text = string.Format(CultureInfo.CurrentUICulture, GetCmsResourceString("aboutcatalog_searchcrawlingnotenabledcrawlsection_note", isEncoded: false), new object[1] { ContextList.ID });
			crawlingInfoRetriveError.Text = GetCmsResourceString("aboutcatalog_proxyservercallerror", isEncoded: true);
			taxonomyInfoRetriveError.Text = GetCmsResourceString("aboutcatalog_notaxonomydata_status", isEncoded: true);
		}
	}

	protected string GetCmsResourceString(string key, bool isEncoded)
	{
		if (!isEncoded)
		{
			return SPHttpUtility.NoEncode((string)GetGlobalResourceObject("cms", key));
		}
		return SPHttpUtility.HtmlEncode((string)GetGlobalResourceObject("cms", key));
	}

	private void SetCrawlTransparencySectionState()
	{
		SearchServiceApplicationProxy searchServiceApplicationProxy = null;
		try
		{
			searchServiceApplicationProxy = SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current) as SearchServiceApplicationProxy;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2208007u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Failed to connect to SSA proxy. {0}", ex);
			crawlerInfoTable.Visible = false;
			crawlingInfoRetriveError.Visible = true;
		}
		if (searchServiceApplicationProxy != null)
		{
			Guid tenantId = ((SPContext.Current.Site.SiteSubscription != null) ? ((Guid)SPContext.Current.Site.SiteSubscription.Id) : Guid.Empty);
			DataTable dataTable = null;
			try
			{
				dataTable = searchServiceApplicationProxy.GetListCrawlInfo(tenantId, SPContext.Current.Site.MakeFullUrl(ContextList.RootFolder.Url));
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2208008u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Failed to call GetListCrawlInfo method from proxy. {0}", ex2);
				crawlerInfoTable.Visible = false;
				crawlingInfoRetriveError.Visible = true;
			}
			if (dataTable != null)
			{
				crawlerInfo.Text = ((dataTable.Rows.Count != 0) ? SPContext.Current.Web.RegionalSettings.TimeZone.UTCToLocalTime((DateTime)dataTable.Rows[0]["TimeStamp"]).ToString(CultureInfo.CurrentCulture) : GetCmsResourceString("aboutcatalog_catalognocrawlinfo_status", isEncoded: true));
				fullCrawlSchedule.Text = ((dataTable.Rows.Count != 0 && dataTable.Rows[0]["FullScheduleInfo"] != null && !string.IsNullOrEmpty(string.Format(CultureInfo.CurrentUICulture, "{0}", new object[1] { dataTable.Rows[0]["FullScheduleInfo"] }))) ? SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentUICulture, "{0}", new object[1] { dataTable.Rows[0]["FullScheduleInfo"] })) : GetCmsResourceString("aboutcatalog_catalogfullcrawlnotscheduled_status", isEncoded: true));
				incrementalCrawlSchedule.Text = ((dataTable.Rows.Count != 0 && dataTable.Rows[0]["IncrementalScheduleInfo"] != null && !string.IsNullOrEmpty(string.Format(CultureInfo.CurrentUICulture, "{0}", new object[1] { dataTable.Rows[0]["IncrementalScheduleInfo"] }))) ? SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentUICulture, "{0}", new object[1] { dataTable.Rows[0]["IncrementalScheduleInfo"] })) : GetCmsResourceString("aboutcatalog_cataloginccrawlnotscheduled_status", isEncoded: true));
				if (dataTable.Rows.Count != 0 && dataTable.Rows[0]["ContinuousCrawlInterval"] != null)
				{
					continuousCrawlSchedule.Text = ((!string.Equals(string.Format(CultureInfo.CurrentUICulture, "{0}", new object[1] { dataTable.Rows[0]["ContinuousCrawlStatus"] }), "Idle")) ? SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentUICulture, GetCmsResourceString("aboutcatalog_catalogcontinuouscrawlschedule_status", isEncoded: false), new object[1] { dataTable.Rows[0]["ContinuousCrawlInterval"] })) : GetCmsResourceString("aboutcatalog_catalogcontinuouscrawldisabled_status", isEncoded: true));
				}
				else
				{
					continuousCrawlSchedule.Text = GetCmsResourceString("aboutcatalog_catalognocrawlinfo_status", isEncoded: true);
				}
			}
			else
			{
				crawlerInfoTable.Visible = false;
				crawlingInfoRetriveError.Visible = true;
			}
		}
		else
		{
			crawlerInfoTable.Visible = false;
			crawlingInfoRetriveError.Visible = true;
		}
	}

	private void SetTaxonomySectionState()
	{
		SPWebApplication webApplication = SPContext.Current.Site.WebApplication;
		UpdateHiddenListJobDefinition value = webApplication.JobDefinitions.GetValue<UpdateHiddenListJobDefinition>("UpdateHiddenListJobDefinition");
		if (value != null)
		{
			bool flag = true;
			bool flag2 = true;
			try
			{
				TimeZone currentTimeZone = TimeZone.CurrentTimeZone;
				DateTime dateTime = SPContext.Current.Web.RegionalSettings.TimeZone.UTCToLocalTime(currentTimeZone.ToUniversalTime(value.LastRunTime));
				taxonomyTimerLastRunTime.Text = dateTime.ToString(CultureInfo.CurrentCulture);
			}
			catch (Exception ex)
			{
				flag = false;
				taxonomyInfoTable.Rows[0].Visible = false;
				ULS.SendTraceTag(2152476u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Failed to extract details for timer job last run time {0}. {1}", "UpdateHiddenListJobDefinition", ex);
			}
			try
			{
				taxonomyTimerJobSchedule.Text = value.Schedule.Description;
			}
			catch (Exception ex2)
			{
				flag2 = false;
				taxonomyInfoTable.Rows[1].Visible = false;
				ULS.SendTraceTag(2208009u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Failed to extract details for timer job schedule {0}. {1}", "UpdateHiddenListJobDefinition", ex2);
			}
			if (!flag && !flag2)
			{
				taxonomyInfoTable.Visible = false;
				taxonomyInfoRetriveError.Visible = true;
			}
		}
		else
		{
			taxonomyInfoTable.Visible = false;
			taxonomyInfoRetriveError.Visible = true;
		}
	}

	private void SetAnonymousSectionState()
	{
		if (PublishingCatalogUtility.GetIsAnonAccessEnabled(ContextList))
		{
			anonymousChangeButton.Text = GetCmsResourceString("aboutcatalog_catalogdisableanonym_btext", isEncoded: false);
			anonymousAccessState.Text = GetCmsResourceString("aboutcatalog_cataloganonymon_note", isEncoded: true);
			anonymousStatus.Value = "on";
		}
		else
		{
			anonymousChangeButton.Text = GetCmsResourceString("aboutcatalog_catalogenableanonym_btext", isEncoded: false);
			anonymousAccessState.Text = GetCmsResourceString("aboutcatalog_cataloganonymoff_note", isEncoded: true);
			anonymousStatus.Value = "off";
		}
	}

	private void PopulateDropDowns()
	{
		if (ContextList == null)
		{
			return;
		}
		PublishingCatalogUtility.GetCatalogConfiguration(ContextList, out var catalogSettings, out var selectedTaxonomyField);
		taxonomyFieldDropdown.Items.Add(new ListItem(Resources.GetString("CatalogConfigTaggingFieldDefault"), "None"));
		taxonomyFieldDropdown.SelectedValue = "None";
		Guid iD = ContextList.ID;
		foreach (SPField field in ContextList.Fields)
		{
			if (!field.Indexed && field.TypeAsString != "TaxonomyFieldType" && Guid.TryParse(field.SourceId, out var result) && result == iD)
			{
				ULS.SendTraceTag(2418644u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Skipping field Name={0}, of type {1}, because it is not site a column.", field.Title, field.TypeAsString);
				continue;
			}
			if (!PublishingCatalogUtility.GetIsFieldValueFriendlyForUrl(field))
			{
				ULS.SendTraceTag(2184129u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Skipping field Name={0}, of type {1}, because it is not valid for a url.", field.Title, field.TypeAsString);
				continue;
			}
			string fieldManagedPropertyName = SearchUtilities.GetFieldManagedPropertyName(field);
			if (string.IsNullOrEmpty(fieldManagedPropertyName))
			{
				continue;
			}
			fieldPicker.AddChoice(fieldManagedPropertyName, field.Title, field.Description, Resources.GetString("GroupItemPickerGroupAll"));
			if (catalogSettings != null && catalogSettings.FurlFields.Contains(fieldManagedPropertyName))
			{
				fieldPicker.AddInitialSelection(fieldManagedPropertyName, field.Title);
			}
			if (field.TypeAsString == "TaxonomyFieldType")
			{
				if (field is TaxonomyField taxFld)
				{
					taxonomyFieldDropdown.Items.Add(new ListItem(field.Title, fieldManagedPropertyName));
					CatalogTaxonomyFieldSettings catalogTaxonomyFieldSettings = new CatalogTaxonomyFieldSettings();
					catalogTaxonomyFieldSettings.SetTaxonomyFieldProperties(taxFld, fieldManagedPropertyName);
					taxFields.Add(catalogTaxonomyFieldSettings);
				}
				if (!string.IsNullOrEmpty(selectedTaxonomyField) && fieldManagedPropertyName == selectedTaxonomyField)
				{
					taxonomyFieldDropdown.SelectedValue = selectedTaxonomyField;
				}
			}
		}
	}

	protected void BtnSaveClick(object sender, EventArgs e)
	{
		if (!SPUtility.ValidateFormDigest() || !base.IsPostBack)
		{
			throw new SPException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		IList<string> furlFields = (IList<string>)fieldPicker.SelectedIds;
		CatalogTaxonomyFieldSettings catalogTaxonomyFieldSettings = null;
		if (string.Compare(taxonomyFieldDropdown.SelectedValue, "None", StringComparison.OrdinalIgnoreCase) != 0)
		{
			catalogTaxonomyFieldSettings = taxFields.Single((CatalogTaxonomyFieldSettings taxField) => taxField.FieldManagedPropertyName == taxonomyFieldDropdown.SelectedValue);
		}
		if (catalogTaxonomyFieldSettings != null)
		{
			catalogTaxonomyFieldSettings.IsSelected = true;
		}
		if (publishCatalog.Checked)
		{
			PublishingCatalogUtility.PublishCatalog(base.Web, ContextList, null, furlFields, taxFields);
		}
		else
		{
			PublishingCatalogUtility.UnPublishCatalog(ContextList);
		}
		if (anonymousStatus.Value == "on" && publishCatalog.Checked)
		{
			PublishingCatalogUtility.EnableAnonymousAccess(base.Web, ContextList);
		}
		if (anonymousStatus.Value == "off" && publishCatalog.Checked)
		{
			PublishingCatalogUtility.DisableAnonymousAccess(ContextList);
		}
		RedirectToFinishUrl();
	}
}
