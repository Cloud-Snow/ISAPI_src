using System;
using System.IO;
using System.Security.Permissions;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using Microsoft.Office.Excel.WebUI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ReportCenterSampleDataFeatureReceiver : SPFeatureReceiver
{
	private const string SampleDashboardName = "Sample Dashboard";

	private const string ReportsLibraryTitleResourceId = "$Resources:spscore,ReportCenterOnet_ReportListInstanceName;";

	private const string ReportsLibraryDescriptionResourceId = "$Resources:spscore,ReportCenterOnet_ReportListInstanceDescription;";

	private const int DashboardsNavNodeId = 1009;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		try
		{
			if (properties == null)
			{
				throw new ArgumentNullException("properties");
			}
			if (properties.Feature == null || properties.Feature.Parent == null || properties.Definition == null || properties.Definition.RootDirectory == null)
			{
				throw new InvalidOperationException();
			}
			object parent = properties.Feature.Parent;
			SPWeb sPWeb = parent as SPWeb;
			if (sPWeb == null && parent is SPSite sPSite)
			{
				sPWeb = sPSite.RootWeb;
			}
			if (sPWeb != null)
			{
				CreateReportsLibrary(sPWeb);
			}
			else
			{
				ULS.SendTraceTag(947352374u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "ReportCenterCreatorFeatureReceiver could not resolve the scope of the activated feature to a web or a site.");
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(947352375u, ULSCat.msoulscat_SPS_BusinessData, ex, "ReportCenterCreatorFeatureReceiver encountered an exception while trying to create a Report Center during feature activation.");
			throw;
		}
	}

	private static SPFile UploadSampleWorkbook(SPWeb parentWeb, SPList reportsLibrary, string templatePath)
	{
		FileStream file = new FileStream(templatePath, FileMode.Open, FileAccess.Read, FileShare.Read);
		return reportsLibrary.RootFolder.Files.Add("SampleWorkbook.xlsx", file);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	private static SPList CreateReportsLibrary(SPWeb parentWeb)
	{
		Guid featureId = new Guid("2510D73F-7109-4ccc-8A1C-314894DEEB3A");
		if (parentWeb.Features[featureId] == null)
		{
			parentWeb.Features.Add(featureId, force: true);
		}
		bool flag = false;
		foreach (SPList list in parentWeb.Lists)
		{
			if (list.RootFolder.Url.EndsWith("ReportsLibrary", StringComparison.Ordinal))
			{
				flag = true;
				break;
			}
		}
		SPList result = null;
		if (!flag)
		{
			Guid uniqueID = checked(parentWeb.Lists.Add(SPUtility.GetLocalizedString("$Resources:spscore,ReportCenterOnet_ReportListInstanceName;", null, (uint)parentWeb.Locale.LCID), SPUtility.GetLocalizedString("$Resources:spscore,ReportCenterOnet_ReportListInstanceDescription;", null, (uint)parentWeb.Locale.LCID), "ReportsLibrary", "2510D73F-7109-4ccc-8A1C-314894DEEB3A", 433, null));
			result = parentWeb.Lists[uniqueID];
		}
		return result;
	}

	private static void CreateSampleDashboard(SPWeb parentWeb, SPList reportsLibrary, SPFile sampleWorkbook)
	{
		SPFile sPFile = null;
		string newKpiListUrl = null;
		try
		{
			sPFile = DashboardPage.CreateDashboard(DashboardPage.DashboardLayout.TwoColumnVertical, "Sample Dashboard", null, null, StringResourceManager.GetStringWithCultureInfo(LocStringId.ReportCenterOnet_SampleDashboardLink, parentWeb.Locale), string.Empty, reportsLibrary, DashboardPage.KpiListCreation.CreateNew, out newKpiListUrl);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(947352376u, ULSCat.msoulscat_SPS_BusinessData, ex, "Failed to create a sample dashboard in {0}.", parentWeb.ServerRelativeUrl);
			sPFile = null;
		}
		if (sPFile != null)
		{
			SPSite site = sPFile.ParentFolder.ParentWeb.Site;
			CreateSampleDashboardWebParts(parentWeb, sPFile, newKpiListUrl, KPIHelper.GetAsAbsoluteUrl(sampleWorkbook.ServerRelativeUrl, site));
			sPFile.Item.Update();
			sPFile.CheckIn(string.Empty, SPCheckinType.MajorCheckIn);
		}
	}

	private static void CreateSampleDashboardWebParts(SPWeb parentWeb, SPFile dashboardFile, string kpiListUrl, string excelWorkbookUrl)
	{
		SPLimitedWebPartManager limitedWebPartManager = dashboardFile.GetLimitedWebPartManager(PersonalizationScope.Shared);
		SPSlicerChoicesWebPart sPSlicerChoicesWebPart = new SPSlicerChoicesWebPart();
		sPSlicerChoicesWebPart.FilterName = StringResourceManager.GetStringWithCultureInfo(LocStringId.SampleDashboardAccountRepFilter_FilterName, parentWeb.Locale);
		sPSlicerChoicesWebPart.Title = StringResourceManager.GetStringWithCultureInfo(LocStringId.SampleDashboardAccountRepFilter_FilterName, parentWeb.Locale);
		sPSlicerChoicesWebPart.FilterMainControlWidthPixels = "0";
		sPSlicerChoicesWebPart.RequireSelection = false;
		sPSlicerChoicesWebPart.AllowMultipleSelections = false;
		sPSlicerChoicesWebPart.TitleIconImageUrl = "/_layouts/images/wp_Filter.gif";
		sPSlicerChoicesWebPart.ChromeType = PartChromeType.None;
		sPSlicerChoicesWebPart.StaticValues.Add(new FilterValuePair("A. Datars"));
		sPSlicerChoicesWebPart.StaticValues.Add(new FilterValuePair("H. Loza"));
		sPSlicerChoicesWebPart.StaticValues.Add(new FilterValuePair("J. Jamjureeruk"));
		sPSlicerChoicesWebPart.StaticValues.Add(new FilterValuePair("M. Piaseczny"));
		sPSlicerChoicesWebPart.StaticValues.Add(new FilterValuePair("P. Khot"));
		limitedWebPartManager.AddWebPart(sPSlicerChoicesWebPart, "FilterZone", 0);
		ContentEditorWebPart contentEditorWebPart = new ContentEditorWebPart();
		contentEditorWebPart.ChromeType = PartChromeType.TitleOnly;
		contentEditorWebPart.Title = StringResourceManager.GetStringWithCultureInfo(LocStringId.DashboardContentEditorWebPart_Title_Text, parentWeb.Locale);
		XmlDocument xmlDocument = new XmlDocument();
		XmlElement xmlElement = xmlDocument.CreateElement("Content", "http://schemas.microsoft.com/WebPart/v2/ContentEditor");
		xmlElement.InnerXml = "<![CDATA[" + StringResourceManager.GetStringWithCultureInfo(LocStringId.SampleDashboardContentEditorWebPart_Content_Text, parentWeb.Locale) + "]]>";
		contentEditorWebPart.Content = xmlElement;
		limitedWebPartManager.AddWebPart(contentEditorWebPart, "TopLeftZone", 0);
		ContactFieldControl contactFieldControl = new ContactFieldControl();
		contactFieldControl.FrameType = FrameType.TitleBarOnly;
		contactFieldControl.Title = StringResourceManager.GetStringWithCultureInfo(LocStringId.SampleDashboardContactWebPart_Title, parentWeb.Locale);
		contactFieldControl.Contact = dashboardFile.ParentFolder.ParentWeb.CurrentUser.ID;
		limitedWebPartManager.AddWebPart(contactFieldControl, "TopRightZone", 0);
		KPIListWebPart kPIListWebPart = new KPIListWebPart();
		kPIListWebPart.Title = StringResourceManager.GetStringWithCultureInfo(LocStringId.SampleDashboardKpiListWebPart_Title, parentWeb.Locale);
		kPIListWebPart.ChromeType = PartChromeType.TitleOnly;
		kPIListWebPart.AlwaysShowFullToolbar = true;
		kPIListWebPart.ListURL = kpiListUrl;
		limitedWebPartManager.AddWebPart(kPIListWebPart, "TopRightZone", 1);
		SPList list = dashboardFile.ParentFolder.ParentWeb.GetList(kpiListUrl);
		SPListItem sPListItem = list.AddItem();
		sPListItem["ContentTypeId"] = new SPContentTypeId("0x00A7470EADF4194e2e9ED1031B61DA088403");
		sPListItem.Update();
		ExcelKpi excelKpi = (ExcelKpi)KpiFactory.GetKpi(sPListItem);
		excelKpi.Title = StringResourceManager.GetStringWithCultureInfo(LocStringId.SampleDashboardKpi1_Title, parentWeb.Locale);
		excelKpi.DataSource = excelWorkbookUrl;
		excelKpi.ValueCell = "Z";
		excelKpi.LowerValuesAreBetter = true;
		excelKpi.Goal = 150.0;
		excelKpi.GoalFromWorkbook = false;
		excelKpi.Warning = 200.0;
		excelKpi.WarningFromWorkbook = false;
		excelKpi.CachingEnabled = false;
		excelKpi.ListItem.Update();
		SPListItem sPListItem2 = list.AddItem();
		sPListItem2["ContentTypeId"] = new SPContentTypeId("0x00A7470EADF4194e2e9ED1031B61DA088403");
		sPListItem2.Update();
		ExcelKpi excelKpi2 = (ExcelKpi)KpiFactory.GetKpi(sPListItem2);
		excelKpi2.Title = StringResourceManager.GetStringWithCultureInfo(LocStringId.SampleDashboardKpi2_Title, parentWeb.Locale);
		excelKpi2.DataSource = excelWorkbookUrl;
		excelKpi2.ValueCell = "Y";
		excelKpi2.LowerValuesAreBetter = false;
		excelKpi2.Goal = 5.0;
		excelKpi2.GoalFromWorkbook = false;
		excelKpi2.Warning = 2.0;
		excelKpi2.WarningFromWorkbook = false;
		excelKpi2.CachingEnabled = false;
		excelKpi2.ListItem.Update();
		ExcelWebRenderer excelWebRenderer = new ExcelWebRenderer();
		excelWebRenderer.WorkbookUri = excelWorkbookUrl;
		excelWebRenderer.ChromeType = PartChromeType.TitleOnly;
		excelWebRenderer.AutoGenerateTitle = false;
		excelWebRenderer.Title = StringResourceManager.GetStringWithCultureInfo(LocStringId.SampleDashboardHeatMapEwr_Title, parentWeb.Locale);
		excelWebRenderer.Height = "280px";
		limitedWebPartManager.AddWebPart(excelWebRenderer, "MiddleLeftZone", 0);
		ExcelWebRenderer excelWebRenderer2 = new ExcelWebRenderer();
		excelWebRenderer2.WorkbookUri = excelWorkbookUrl;
		excelWebRenderer2.ChromeType = PartChromeType.TitleOnly;
		excelWebRenderer2.AutoGenerateTitle = false;
		excelWebRenderer2.Title = StringResourceManager.GetStringWithCultureInfo(LocStringId.SampleDashboardMinCountsEwr_Title, parentWeb.Locale);
		excelWebRenderer2.Height = "170px";
		excelWebRenderer2.AllowPivotSpecificOperations = true;
		excelWebRenderer2.VisibleItem = "B";
		limitedWebPartManager.AddWebPart(excelWebRenderer2, "MiddleLeftZone", 1);
		ExcelWebRenderer excelWebRenderer3 = new ExcelWebRenderer();
		excelWebRenderer3.WorkbookUri = excelWorkbookUrl;
		excelWebRenderer3.ChromeType = PartChromeType.TitleOnly;
		excelWebRenderer3.AutoGenerateTitle = false;
		excelWebRenderer3.Title = StringResourceManager.GetStringWithCultureInfo(LocStringId.SampleDashboardTotalCountsEwr_Title, parentWeb.Locale);
		excelWebRenderer3.Height = "485px";
		excelWebRenderer3.AllowPivotSpecificOperations = true;
		excelWebRenderer3.VisibleItem = "CC";
		limitedWebPartManager.AddWebPart(excelWebRenderer3, "MiddleRightZone", 0);
		ConnectFilterToEwr(limitedWebPartManager, sPSlicerChoicesWebPart, excelWebRenderer2, "PP", excelWorkbookUrl);
		ConnectFilterToEwr(limitedWebPartManager, sPSlicerChoicesWebPart, excelWebRenderer3, "QQ", excelWorkbookUrl);
	}

	private static void ConnectFilterToEwr(SPLimitedWebPartManager wpManager, SPSlicerChoicesWebPart filter, ExcelWebRenderer ewr, string paramName, string workbookName)
	{
		TransformableFilterValuesToFilterValuesTransformer transformableFilterValuesToFilterValuesTransformer = new TransformableFilterValuesToFilterValuesTransformer();
		transformableFilterValuesToFilterValuesTransformer.MappedConsumerParameterName = paramName;
		ewr.WorkbookUri = workbookName;
		wpManager.SPConnectWebParts(filter, GetProviderConnectionPoint(wpManager, filter, typeof(ITransformableFilterValues)), ewr, GetConsumerConnectionPoint(wpManager, ewr, typeof(IFilterValues)), transformableFilterValuesToFilterValuesTransformer);
	}

	private static ProviderConnectionPoint GetProviderConnectionPoint(SPLimitedWebPartManager wpManager, System.Web.UI.WebControls.WebParts.WebPart part, Type interfaceType)
	{
		foreach (ProviderConnectionPoint providerConnectionPoint in wpManager.GetProviderConnectionPoints(part))
		{
			if (providerConnectionPoint.InterfaceType == interfaceType)
			{
				return providerConnectionPoint;
			}
		}
		return null;
	}

	private static ConsumerConnectionPoint GetConsumerConnectionPoint(SPLimitedWebPartManager wpManager, System.Web.UI.WebControls.WebParts.WebPart part, Type interfaceType)
	{
		foreach (ConsumerConnectionPoint consumerConnectionPoint in wpManager.GetConsumerConnectionPoints(part))
		{
			if (consumerConnectionPoint.InterfaceType == interfaceType)
			{
				return consumerConnectionPoint;
			}
		}
		return null;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public ReportCenterSampleDataFeatureReceiver()
	{
	}
}
