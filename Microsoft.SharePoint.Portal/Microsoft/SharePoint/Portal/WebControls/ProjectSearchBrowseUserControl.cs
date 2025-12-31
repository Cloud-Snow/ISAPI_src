using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.Project;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ProjectSearchBrowseUserControl : UserControl
{
	private const string SetVariablesTemplate = "Sys.Debug.trace('loading MyRecsVariables');\r\n                                                    var MyRecsVariables = new Object(); \r\n                                                    MyRecsVariables.Mode = {0}; \r\n                                                    MyRecsVariables.Category = {1}; \r\n                                                    MyRecsVariables.WebPartClientID = \"{2}\";\r\n                                                    MyRecsVariables.UserControlClientID = \"{3}\";\r\n                                                    MyRecsVariables.DisplayResultCount = {4};\r\n                                                    MyRecsVariables.MoreResultsIncrement = {5};\r\n                                                    MyRecsVariables.MaxResultsToShow = {6};\r\n                                                    MyRecsVariables.FollowText = \"{7}\";\r\n                                                    MyRecsVariables.StopFollowText = \"{8}\";\r\n                                                    MyRecsVariables.ProcessingText = \"{9}\";";

	private static int[] DisplayResultCountsByMode = new int[3] { 10, 5, 5 };

	private static int[] MaxResultsByMode = new int[3] { 30, 10, 10 };

	private static int MoreResultsIncrement = 5;

	private static string[] UrlLengthStringsByMode = new string[3] { "55", "55", "55" };

	public ProjectDisplayMode Mode { get; set; }

	public string AllRecommendationsUrl { get; protected set; }

	public string CategoryString { get; set; }

	public string UrlLength { get; protected set; }

	public string CachedBlobString { get; protected set; }

	public string Title { get; set; }

	public string Description { get; set; }

	public string RefreshText { get; set; }

	public string SetVariablesScript { get; set; }

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		ProjectDiscoveryCategory categoryFromString = ProjectDiscoveryHelper.GetCategoryFromString(CategoryString);
		Type type = GetType();
		ScriptLink.RegisterOnDemand(Page, "MySiteRecommendations.js", localizable: false);
		int num = DisplayResultCountsByMode[(int)Mode];
		int num2 = MaxResultsByMode[(int)Mode];
		RefreshText = StringResourceManager.GetString(LocStringId.ProjectDiscovery_Refresh_Text);
		string text = StringResourceManager.GetString(LocStringId.ProjectDiscovery_Follow_Text);
		string text2 = StringResourceManager.GetString(LocStringId.ProjectDiscovery_StopFollowing_Text);
		string text3 = StringResourceManager.GetString(LocStringId.ProjectDiscovery_Processing_Text);
		SetVariablesScript = string.Format(CultureInfo.InvariantCulture, "Sys.Debug.trace('loading MyRecsVariables');\r\n                                                    var MyRecsVariables = new Object(); \r\n                                                    MyRecsVariables.Mode = {0}; \r\n                                                    MyRecsVariables.Category = {1}; \r\n                                                    MyRecsVariables.WebPartClientID = \"{2}\";\r\n                                                    MyRecsVariables.UserControlClientID = \"{3}\";\r\n                                                    MyRecsVariables.DisplayResultCount = {4};\r\n                                                    MyRecsVariables.MoreResultsIncrement = {5};\r\n                                                    MyRecsVariables.MaxResultsToShow = {6};\r\n                                                    MyRecsVariables.FollowText = \"{7}\";\r\n                                                    MyRecsVariables.StopFollowText = \"{8}\";\r\n                                                    MyRecsVariables.ProcessingText = \"{9}\";", (int)Mode, (int)categoryFromString, Parent.ClientID, ClientID, num, MoreResultsIncrement, num2, text, text2, text3);
		string script = ScriptLink.BuildInteractiveOnDemandScript("MySiteRecommendations.js", "MyRecs.OnLoad");
		SPPageContentManager.RegisterStartupScript(Page, type, "AddMyRecsOnLoad", script);
	}

	protected void Page_Load(object sender, EventArgs e)
	{
		ULS.SendTraceTag(374977u, ULSCat.msoulscat_SPS_ProjectDiscovery, ULSTraceLevel.Verbose, "ProjectSearchBrowseUserControl - mode " + Mode);
		CategoryString = (string.IsNullOrEmpty(CategoryString) ? ProjectDiscoveryHelper.GetCategoryStringFromPage(Page) : ProjectDiscoveryHelper.VerifyCategoryString(CategoryString));
		Title = ProjectDiscoveryHelper.GetTitleForModeAndCategory(Mode, CategoryString);
		Description = ProjectDiscoveryHelper.GetDescriptionForMode(Mode);
		UrlLength = UrlLengthStringsByMode[(int)Mode];
		Uri allRecommendationsUri = ProjectDiscoveryHelper.GetAllRecommendationsUri(CategoryString);
		if (allRecommendationsUri != null)
		{
			AllRecommendationsUrl = allRecommendationsUri.ToString();
		}
	}
}
