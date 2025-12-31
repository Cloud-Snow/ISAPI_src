using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Excel.WebUI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SPAddDashboard : SPAddReportPage
{
	private const string HorizontalFilterZone = "H";

	private const string VerticalFilterZoneOneColumn = "V1";

	private const string VerticalFilterZoneTwoColumn = "V2";

	protected Button okButton;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox TextBoxTitle;

	protected DropDownList LocationLibraryDropDown;

	protected IndentingDropDownList LocationFolderDropDown;

	protected RadioButton CreateNavBarLinkYesRadioButton;

	protected RadioButton CreateNavBarLinkNoRadioButton;

	protected DropDownList NavBarLinkTargetsDropDown;

	protected ListBox FilterZoneDropDown;

	protected RadioButton createKPIListRadioButton;

	protected RadioButton selectKPIListLaterRadioButton;

	protected RadioButton dontCreateKPIListRadioButton;

	private SPDocumentLibrary currentDocLib;

	protected override SPDocumentLibrary CurrentDocLib
	{
		get
		{
			if (currentDocLib == null && LocationLibraryDropDown.SelectedIndex >= 0)
			{
				currentDocLib = SPContext.Current.Web.Lists[new Guid(LocationLibraryDropDown.SelectedValue)] as SPDocumentLibrary;
			}
			return currentDocLib;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		LocationLibraryDropDown.SelectedIndexChanged += LocationLibraryDropDown_SelectedIndexChanged;
		base.OnLoad(e);
	}

	private void LocationLibraryDropDown_SelectedIndexChanged(object sender, EventArgs e)
	{
		LocationFolderDropDown.Items.Clear();
		SPList sPList = CurrentDocLib;
		AddFolderToDropDownRecursive(LocationFolderDropDown, sPList.RootFolder, 0);
	}

	protected override void OnPreRender(EventArgs e)
	{
		SPWeb web = SPContext.Current.Web;
		if (LocationLibraryDropDown.Items.Count == 0)
		{
			SPList sPList = null;
			foreach (SPList list in web.Lists)
			{
				if (!(list is SPDocumentLibrary))
				{
					continue;
				}
				bool flag = false;
				foreach (SPContentType contentType in list.ContentTypes)
				{
					if (contentType.Id.IsChildOf(DashboardPage.DashboardContentTypeId))
					{
						flag = true;
						break;
					}
				}
				if (flag)
				{
					LocationLibraryDropDown.Items.Add(new ListItem(list.Title, list.ID.ToString()));
					if (sPList == null)
					{
						sPList = list;
					}
				}
			}
			if (LocationLibraryDropDown.Items.Count == 1)
			{
				LocationLibraryDropDown.Enabled = false;
			}
			bool flag2 = false;
			SPDocumentLibrary listFromQueryString = GetListFromQueryString(throwIfNotFound: false);
			if (listFromQueryString != null)
			{
				sPList = listFromQueryString;
			}
			else if ((sPList = GetListFromCookie()) != null)
			{
				flag2 = true;
			}
			else
			{
				sPList = CurrentDocLib;
			}
			if (sPList == null)
			{
				LocationLibraryDropDown.Enabled = false;
				LocationFolderDropDown.Enabled = false;
				okButton.Enabled = false;
			}
			else
			{
				ListItem listItem = LocationLibraryDropDown.Items.FindByValue(sPList.ID.ToString());
				if (listItem != null)
				{
					listItem.Selected = true;
				}
				LocationFolderDropDown.Items.Clear();
				AddFolderToDropDownRecursive(LocationFolderDropDown, sPList.RootFolder, 0);
				string text = null;
				text = ((!flag2) ? SPRequestParameterUtility.GetValue<string>(Page.Request, "RootFolder") : GetFolderFromCookie());
				ListItem listItem2 = LocationFolderDropDown.Items.FindByValue(text);
				if (listItem2 != null)
				{
					listItem2.Selected = true;
				}
			}
		}
		bool flag3 = false;
		if (web.DoesUserHavePermissions(SPBasePermissions.AddAndCustomizePages))
		{
			try
			{
				if (NavBarLinkTargetsDropDown.Items.Count == 0)
				{
					foreach (SPNavigationNode item in web.Navigation.QuickLaunch)
					{
						ListItem listItem3 = new ListItem(item.Title, item.Id.ToString(CultureInfo.InvariantCulture));
						if (string.Compare(item.Title, StringResourceManager.GetString(LocStringId.AddDashboard_DashboardNavNodeName), StringComparison.CurrentCultureIgnoreCase) == 0)
						{
							listItem3.Selected = true;
						}
						NavBarLinkTargetsDropDown.Items.Add(listItem3);
					}
				}
				flag3 = true;
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(930116151u, ULSCat.msoulscat_SPS_BusinessData, ex, "Could not retrieve the contents of the QuickLaunch.");
				NavBarLinkTargetsDropDown.Items.Clear();
			}
		}
		if (!flag3)
		{
			CreateNavBarLinkNoRadioButton.Checked = true;
			CreateNavBarLinkNoRadioButton.Enabled = false;
			CreateNavBarLinkYesRadioButton.Enabled = false;
			NavBarLinkTargetsDropDown.Enabled = false;
		}
		if (NavBarLinkTargetsDropDown.Items.Count == 0)
		{
			CreateNavBarLinkNoRadioButton.Enabled = true;
			CreateNavBarLinkNoRadioButton.Checked = true;
			CreateNavBarLinkYesRadioButton.Enabled = false;
			CreateNavBarLinkYesRadioButton.Checked = false;
			NavBarLinkTargetsDropDown.Enabled = false;
		}
		else
		{
			CreateNavBarLinkNoRadioButton.Attributes.Add("onclick", "document.getElementById('" + NavBarLinkTargetsDropDown.ClientID + "').disabled=true");
			CreateNavBarLinkYesRadioButton.Attributes.Add("onclick", "document.getElementById('" + NavBarLinkTargetsDropDown.ClientID + "').disabled=false");
		}
		if (FilterZoneDropDown.Items.Count == 0)
		{
			FilterZoneDropDown.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.AddDashboard_HorizontalFilterZone), "H"));
			FilterZoneDropDown.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.AddDashboard_VerticalFilterZoneOneColumn), "V1"));
			FilterZoneDropDown.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.AddDashboard_VerticalFilterZoneTwoColumn), "V2"));
			FilterZoneDropDown.SelectedIndex = 2;
		}
		if (!web.DoesUserHavePermissions(SPBasePermissions.ManageLists))
		{
			createKPIListRadioButton.Checked = false;
			createKPIListRadioButton.Enabled = false;
			selectKPIListLaterRadioButton.Checked = true;
		}
		else
		{
			createKPIListRadioButton.Checked = true;
			createKPIListRadioButton.Enabled = true;
		}
	}

	private void AddFolderToDropDownRecursive(DropDownList dropDown, SPFolder folder, int step)
	{
		checked
		{
			string text;
			if (step == 0)
			{
				text = StringResourceManager.GetString(LocStringId.SiteAdminCreateDashboard_TopLevelFolderName);
			}
			else
			{
				StringBuilder stringBuilder = new StringBuilder(50);
				for (int i = 0; i < step; i++)
				{
					stringBuilder.Append("  ");
				}
				stringBuilder.Append(folder.Name);
				text = stringBuilder.ToString();
			}
			dropDown.Items.Add(new ListItem(text, folder.ServerRelativeUrl));
			SortedDictionary<string, SPFolder> sortedDictionary = new SortedDictionary<string, SPFolder>(StringComparer.OrdinalIgnoreCase);
			foreach (SPFolder subFolder in folder.SubFolders)
			{
				if (string.Compare(subFolder.Name, "Forms", StringComparison.CurrentCultureIgnoreCase) != 0)
				{
					sortedDictionary.Add(subFolder.Name, subFolder);
				}
			}
			foreach (SPFolder value in sortedDictionary.Values)
			{
				AddFolderToDropDownRecursive(dropDown, value, step + 1);
			}
			if (step == 0)
			{
				dropDown.Enabled = sortedDictionary.Count > 0;
			}
		}
	}

	protected override string CreateReportPage()
	{
		DashboardPage.DashboardLayout dashboardLayout = FilterZoneDropDown.SelectedValue switch
		{
			"H" => DashboardPage.DashboardLayout.ThreeColumnHorizontal, 
			"V1" => DashboardPage.DashboardLayout.OneColumnVertical, 
			_ => DashboardPage.DashboardLayout.TwoColumnVertical, 
		};
		DashboardPage.KpiListCreation kpiListCreation = DashboardPage.KpiListCreation.CreateNew;
		if (selectKPIListLaterRadioButton.Checked)
		{
			kpiListCreation = DashboardPage.KpiListCreation.SelectExistingLater;
		}
		else if (dontCreateKPIListRadioButton.Checked)
		{
			kpiListCreation = DashboardPage.KpiListCreation.DoNotCreate;
		}
		int? navNodeId = ((CreateNavBarLinkNoRadioButton.Checked || NavBarLinkTargetsDropDown.SelectedIndex == -1) ? ((int?)null) : new int?(int.Parse(NavBarLinkTargetsDropDown.SelectedValue, NumberStyles.Any, CultureInfo.InvariantCulture)));
		string newKpiListUrl = null;
		SPFile sPFile;
		try
		{
			sPFile = DashboardPage.CreateDashboard(dashboardLayout, TextBoxFileName.Text, LocationFolderDropDown.SelectedValue, navNodeId, TextBoxTitle.Text, TextBoxDescription.Text, CurrentDocLib, kpiListCreation, out newKpiListUrl);
		}
		catch (Exception ex)
		{
			if (!(ex is SPException { ErrorCode: -2130575257 }))
			{
				ULS.SendExceptionTag(930116152u, ULSCat.msoulscat_SPS_BusinessData, ex, "Error updating dashboard: {0}.", TextBoxFileName.Text);
			}
			throw new ArgumentException(ex.Message);
		}
		SPWeb web = SPContext.Current.Web;
		try
		{
			CreateDefaultWebParts(web, sPFile.Url, dashboardLayout, kpiListCreation, newKpiListUrl);
		}
		catch (SPException ex3)
		{
			sPFile.Delete();
			ULS.SendExceptionTag(930116153u, ULSCat.msoulscat_SPS_BusinessData, ex3, "Exception thrown trying to create new Dashboard.");
			throw new ArgumentException(ex3.Message);
		}
		catch (ArgumentException ex4)
		{
			sPFile.Delete();
			ULS.SendExceptionTag(930116193u, ULSCat.msoulscat_SPS_BusinessData, ex4, "Exception thrown trying to create new Dashboard.");
			throw new ArgumentException(ex4.Message);
		}
		catch (Exception ex5)
		{
			sPFile.Delete();
			ULS.SendExceptionTag(930116194u, ULSCat.msoulscat_SPS_BusinessData, ex5, "Exception thrown trying to create new Dashboard.");
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.MultiPage_ErrorMessage_GeneralException));
		}
		SaveListAndFolderToCookies(CurrentDocLib.ID.ToString(), LocationFolderDropDown.SelectedValue);
		return web.Url + "/" + sPFile.Url;
	}

	private void CreateDefaultWebParts(SPWeb web, string fileUrl, DashboardPage.DashboardLayout dashBoardLayout, DashboardPage.KpiListCreation createOption, string newKpiListUrl)
	{
		SPSite site = SPContext.Current.Site;
		SPLimitedWebPartManager limitedWebPartManager = web.GetLimitedWebPartManager(fileUrl, PersonalizationScope.Shared);
		ApplyFiltersWebPart applyFiltersWebPart = (ApplyFiltersWebPart)AddWebPart("filteractions.dwp", site, limitedWebPartManager, "FilterZone");
		if (applyFiltersWebPart != null)
		{
			applyFiltersWebPart.ChromeType = PartChromeType.None;
			applyFiltersWebPart.Align = ApplyFiltersButtonAlign.Center;
			limitedWebPartManager.SaveChanges(applyFiltersWebPart);
		}
		ContactFieldControl contactFieldControl = (ContactFieldControl)AddWebPart("contactwp.dwp", site, limitedWebPartManager, "TopRightZone");
		if (contactFieldControl != null)
		{
			contactFieldControl.Contact = SPControl.GetContextWeb(Context).CurrentUser.ID;
			contactFieldControl.ChromeType = PartChromeType.TitleOnly;
			limitedWebPartManager.SaveChanges(contactFieldControl);
		}
		ContentEditorWebPart contentEditorWebPart = (ContentEditorWebPart)AddWebPart("mscontenteditor.dwp", site, limitedWebPartManager, "TopLeftZone");
		if (contentEditorWebPart != null)
		{
			contentEditorWebPart.Title = StringResourceManager.GetString(LocStringId.DashboardContentEditorWebPart_Title_Text);
			contentEditorWebPart.ChromeType = PartChromeType.None;
			limitedWebPartManager.SaveChanges(contentEditorWebPart);
		}
		if (createOption != DashboardPage.KpiListCreation.DoNotCreate)
		{
			string kpiZone = DashboardPage.GetKpiZone(dashBoardLayout);
			KPIListWebPart kPIListWebPart = (KPIListWebPart)AddWebPart("KpiListWebPart.dwp", site, limitedWebPartManager, kpiZone);
			if (kPIListWebPart != null)
			{
				kPIListWebPart.ChromeType = PartChromeType.TitleOnly;
				kPIListWebPart.AlwaysShowFullToolbar = true;
				if (createOption == DashboardPage.KpiListCreation.CreateNew && !string.IsNullOrEmpty(newKpiListUrl))
				{
					kPIListWebPart.ListURL = newKpiListUrl;
					int length = newKpiListUrl.LastIndexOf('/');
					kPIListWebPart.TitleUrl = newKpiListUrl.Substring(0, length);
				}
				limitedWebPartManager.SaveChanges(kPIListWebPart);
			}
		}
		string relatedLinksZone = DashboardPage.GetRelatedLinksZone(dashBoardLayout);
		if (!string.IsNullOrEmpty(relatedLinksZone))
		{
			System.Web.UI.WebControls.WebParts.WebPart webPart = AddWebPart("summarylink.webpart", site, limitedWebPartManager, relatedLinksZone);
			if (webPart != null)
			{
				webPart.Title = StringResourceManager.GetString(LocStringId.SummaryLinkWebPart_Title_Text);
				limitedWebPartManager.SaveChanges(webPart);
			}
		}
		relatedLinksZone = DashboardPage.GetEwr1Zone(dashBoardLayout);
		if (!string.IsNullOrEmpty(relatedLinksZone))
		{
			ExcelWebRenderer excelWebRenderer = (ExcelWebRenderer)AddWebPart("Microsoft.Office.Excel.WebUI.dwp", site, limitedWebPartManager, relatedLinksZone);
			if (excelWebRenderer != null)
			{
				excelWebRenderer.ChromeType = PartChromeType.TitleOnly;
				limitedWebPartManager.SaveChanges(excelWebRenderer);
			}
		}
		relatedLinksZone = DashboardPage.GetEwr2Zone(dashBoardLayout);
		if (!string.IsNullOrEmpty(relatedLinksZone))
		{
			ExcelWebRenderer excelWebRenderer2 = (ExcelWebRenderer)AddWebPart("Microsoft.Office.Excel.WebUI.dwp", site, limitedWebPartManager, relatedLinksZone);
			if (excelWebRenderer2 != null)
			{
				excelWebRenderer2.ChromeType = PartChromeType.TitleOnly;
				limitedWebPartManager.SaveChanges(excelWebRenderer2);
			}
		}
	}
}
