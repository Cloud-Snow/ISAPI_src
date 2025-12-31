using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using System.Xml.XPath;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>The user interface (UI) control that displays the results for a search query to a federated location.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ComVisible(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:TopFederatedResultsWebPart")]
public class TopFederatedResultsWebPart : SearchResultsBaseWebPart
{
	private string _LocationPriorityList;

	private QueryManager _Qdra;

	/// <summary>Gets or sets the list of locations configured for the Top Federated Results Web Part, in priority order.</summary>
	/// <returns>A string containing the location names, separated by semi-colons (";"), in order of priority (highest to lowest).</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string LocationPriorityList
	{
		get
		{
			return _LocationPriorityList;
		}
		set
		{
			_LocationPriorityList = value;
		}
	}

	/// <summary>Gets the tool part for the Top Federated Results Web Part.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.WebControls.TopFederatedResultsToolPart" /> object.</returns>
	protected override ToolPart ToolPart => new TopAnswerToolPart();

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.WebControls.TopFederatedResultsWebPart" /> class.</summary>
	public TopFederatedResultsWebPart()
	{
		base.ResultsPerPage = 1;
	}

	protected override void OnInit(EventArgs e)
	{
		string name = Title + " OnInit";
		using (new SPMonitoredScope(name))
		{
			DateTime now = DateTime.Now;
			try
			{
				_Qdra = SharedQueryManager.GetInstance(Page).QueryManager;
				base.OnInit(e);
			}
			catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, base.ShowMessages));
				if (ex.InnerException != null)
				{
					_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex.ToString());
				}
			}
			catch (Exception ex2)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, base.ShowMessages));
			}
			if (_Qdra != null)
			{
				_Qdra.TraceLog.Report(this, "TopAnswer::OnInit", DateTime.Now - now);
			}
		}
	}

	protected override void CreateChildControls()
	{
		string name = Title + " CreateChildControls";
		using (new SPMonitoredScope(name))
		{
			DateTime now = DateTime.Now;
			base.CreateChildControls();
			if (_Qdra != null)
			{
				_Qdra.TraceLog.Report(this, "TopAnswer::CreateChildControls", DateTime.Now - now);
			}
		}
	}

	/// <summary>Creates the System.Xml.XPath.XPathNavigation object containing the results data from the federated search location.</summary>
	/// <returns>
	/// Returns <see cref="T:System.Xml.XPath.XPathNavigator" />.
	/// </returns>
	/// <param name="viewPath"></param>
	protected override XPathNavigator GetXPathNavigator(string viewPath)
	{
		try
		{
			if (Page.IsCallback)
			{
				base.ShouldRender = false;
				return null;
			}
			EnsureWebpartReady();
			TopFederatedResultsDatasource topFederatedResultsDatasource = DataSource as TopFederatedResultsDatasource;
			XPathNavigator xPathNavigator = topFederatedResultsDatasource.GetView().GetXPathNavigator(null);
			if (xPathNavigator == null)
			{
				return xPathNavigator;
			}
			RecordDataXmlAsInfo(xPathNavigator);
			if (!base.UseLocationVisualization)
			{
				return xPathNavigator;
			}
			TopFederatedResultsDatasourceView topFederatedResultsDatasourceView = topFederatedResultsDatasource.GetView() as TopFederatedResultsDatasourceView;
			LocationConfiguration locationConfiguration = null;
			if (topFederatedResultsDatasourceView == null)
			{
				ULS.SendTraceTag(1684944436u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "There is no dataview so there are no results.");
				return null;
			}
			if (topFederatedResultsDatasourceView.ResultLocation == null)
			{
				ULS.SendTraceTag(1684944437u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "No result location was returned by qdra. So returning null as navigator.");
				return null;
			}
			locationConfiguration = topFederatedResultsDatasourceView.ResultLocation.Config;
			if (locationConfiguration == null)
			{
				ULS.SendTraceTag(1684944438u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "The configuration for the results location returned qdra is null. Returning null navigator.");
				return null;
			}
			Visualization topAnswerVisualization = locationConfiguration.TopAnswerVisualization;
			if (topAnswerVisualization == null)
			{
				ULS.SendTraceTag(1684944439u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "Top answer visualisation is null for the result location.");
				return null;
			}
			if (!string.Equals(Xsl, topAnswerVisualization.Xsl, StringComparison.Ordinal))
			{
				Xsl = topAnswerVisualization.Xsl;
			}
			base.SampleData = topAnswerVisualization.SampleData;
			base.PropertiesToRetrieve = topAnswerVisualization.Properties;
			return xPathNavigator;
		}
		catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, base.ShowMessages));
			if (ex.InnerException != null)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex.ToString());
			}
		}
		catch (Exception ex2)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, base.ShowMessages));
		}
		return null;
	}

	/// <summary>Sets the values for the <see cref="T:Microsoft.Office.Server.Search.Query.QueryInfo" /> object if query logging is enabled.</summary>
	protected override void SetQueryInfoValues()
	{
		if (base.QueryInfo == null)
		{
			ULS.SendTraceTag(1684944440u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "QueryInfo object is null");
			base.ShouldLogQuery = false;
			return;
		}
		base.SetQueryInfoValues();
		if (!(DataSource is TopFederatedResultsDatasource topFederatedResultsDatasource))
		{
			ULS.SendTraceTag(1684944441u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "TopFederatedResultsWebPart: Data source is null. Setting ShouldLogQuery to false");
			base.ShouldLogQuery = false;
		}
		else if (topFederatedResultsDatasource.GetView() is TopFederatedResultsDatasourceView { ResultLocation: not null } topFederatedResultsDatasourceView)
		{
			base.QueryInfo.Location = topFederatedResultsDatasourceView.ResultLocation.Config.InternalName;
			base.QueryInfo.QueryGuid = topFederatedResultsDatasourceView.ResultLocation.QueryInfo.QueryGuid;
		}
	}

	/// <summary>Creates the data source control for the Top Federated Results Web Part.</summary>
	protected override void CreateDataSource()
	{
		DataSource = new TopFederatedResultsDatasource(this);
	}

	/// <summary>Configures the Top Federated Results Web Part's connection to the federated location.</summary>
	protected override void ConfigureDataSourceProperties()
	{
		base.ConfigureDataSourceProperties();
		if (!(DataSource is TopFederatedResultsDatasource topFederatedResultsDatasource))
		{
			throw new WebPartPageUserException(_DataSourceIsNullError);
		}
		topFederatedResultsDatasource.LocationPriorityList = LocationPriorityList;
	}

	/// <summary>Sets the XSLT used to display the search results, properties retrieved, and sample data for the Top Federated Results Web Part.</summary>
	protected override void SetVisualization()
	{
		string xsl = Microsoft.Office.Server.Search.Administration.FederationUtility.LiveSearchTopAnswerXsl;
		if (!(DataSource is TopFederatedResultsDatasource topFederatedResultsDatasource))
		{
			throw new WebPartPageUserException(_DataSourceIsNullError);
		}
		if (!(topFederatedResultsDatasource.GetView() is TopFederatedResultsDatasourceView topFederatedResultsDatasourceView))
		{
			ULS.SendTraceTag(1731355243u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "There is no dataview so there are no results.");
		}
		else if (topFederatedResultsDatasourceView.LocationList != null && topFederatedResultsDatasourceView.LocationList.Count > 0 && topFederatedResultsDatasourceView.LocationList[0].Config != null && topFederatedResultsDatasourceView.LocationList[0].Config.TopAnswerVisualization != null && !string.IsNullOrEmpty(topFederatedResultsDatasourceView.LocationList[0].Config.TopAnswerVisualization.Xsl))
		{
			xsl = topFederatedResultsDatasourceView.LocationList[0].Config.TopAnswerVisualization.Xsl;
		}
		if (base.UseLocationVisualization)
		{
			Xsl = xsl;
		}
		base.SampleData = Microsoft.Office.Server.Search.Administration.FederationUtility.OpenSearchSampleData;
	}
}
