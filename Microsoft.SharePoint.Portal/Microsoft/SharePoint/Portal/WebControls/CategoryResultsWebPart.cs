using System;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using System.Xml.XPath;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:CategoryResultsWebPart")]
public sealed class CategoryResultsWebPart : DataFormWebPart
{
	private const string ColumnQueryStringParam = "Column";

	private const string ValueQueryStringParam = "Value";

	private const string ColumnDisplayNameQueryStringParam = "ColumnDisplayName";

	private const string SortFieldParamterKey = "dvt_sortfield";

	private const string SortDirParamterKey = "dvt_sortdir";

	private const string FilterByColumnName = "sdwp_FilterByColumnName";

	private const string FilterByValue = "sdwp_FilterByValue";

	private const string ColumnToken = "__COLUMN__";

	private const string ValueToken = "__VALUE__";

	private string filterField = string.Empty;

	private string filterValue = string.Empty;

	private string filterFieldDisplayName = string.Empty;

	private string _ViewFields = string.Empty;

	private string _WebUrl = string.Empty;

	private string _QueryOverride = string.Empty;

	private string Column
	{
		get
		{
			if (string.IsNullOrEmpty(filterField))
			{
				string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "Column");
				if (!string.IsNullOrEmpty(value))
				{
					filterField = value;
				}
			}
			return filterField;
		}
	}

	private string ColumnValue
	{
		get
		{
			if (string.IsNullOrEmpty(filterValue))
			{
				string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "Value");
				if (!string.IsNullOrEmpty(value))
				{
					filterValue = value;
				}
			}
			return filterValue;
		}
	}

	private string ColumnDisplayName
	{
		get
		{
			if (string.IsNullOrEmpty(filterFieldDisplayName))
			{
				string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "ColumnDisplayName");
				if (!string.IsNullOrEmpty(value))
				{
					filterFieldDisplayName = value;
				}
			}
			return filterFieldDisplayName;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("CategoryResultsWebPart_ViewFields_Label", "", "CategoryResultsWebPart_ViewFields_ToolTip")]
	[WebBrowsable(true)]
	public string ViewFields
	{
		get
		{
			if (!string.IsNullOrEmpty(_ViewFields))
			{
				return _ViewFields;
			}
			return "<ViewFields><FieldRef Name=\"Title\" /><FieldRef Name=\"URL\"  /><FieldRef Name=\"Description\" /></ViewFields>";
		}
		set
		{
			_ViewFields = value;
		}
	}

	[ManagedLink]
	[Personalizable(PersonalizationScope.Shared)]
	[Resources("CategoryResultsWebPart_WebUrl_Label", "", "SearchBox_DDLabel_ToolTip")]
	[WebBrowsable(true)]
	public string WebUrl
	{
		get
		{
			if (!string.IsNullOrEmpty(_WebUrl))
			{
				return _WebUrl;
			}
			if (HttpContext.Current != null)
			{
				return SPControl.GetContextWeb(HttpContext.Current).ServerRelativeUrl;
			}
			return string.Empty;
		}
		set
		{
			_WebUrl = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("CategoryResultsWebPart_WebUrl_Label", "", "SearchBox_DDLabel_ToolTip")]
	[WebBrowsable(false)]
	public string QueryOverride
	{
		get
		{
			if (!string.IsNullOrEmpty(_QueryOverride))
			{
				return _QueryOverride;
			}
			return string.Empty;
		}
		set
		{
			_QueryOverride = value;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string LoadResource(string strId)
	{
		string text = StringResourceManager.GetStringByStringId(strId);
		if (string.IsNullOrEmpty(text))
		{
			text = base.LoadResource(strId);
		}
		return text;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void DataBind()
	{
		try
		{
			EmptyQuery();
			base.DataBind();
			ForceTransformRerun();
			EnsureQuery();
			base.DataBind();
		}
		catch (InvalidOperationException ex)
		{
			ULS.SendTraceTag(926508915u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "CategoryResultsWebpart::DataBind() caught exception: " + ex.Message);
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(926508916u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "CategoryResultsWebpart::DataBind() caught exception: " + ex2.Message);
		}
	}

	protected override bool ConnectToDataSourceControl()
	{
		return base.ConnectToDataSourceControl();
	}

	protected override XPathNavigator GetXPathNavigator(string viewPath)
	{
		ObjectCacheDataSource objectCacheDataSource = DataSource as ObjectCacheDataSource;
		objectCacheDataSource.WebUrl = WebUrl;
		return objectCacheDataSource.GetView().GetXPathNavigator(null);
	}

	protected override void ModifyXsltArgumentList(ArgumentClassWrapper argList)
	{
		SiteDirectoryRuntime value = new SiteDirectoryRuntime(this);
		argList.AddExtensionObject("http://schemas.microsoft.com/WebParts/v3/SiteDirectory/runtime", value);
		if (!string.IsNullOrEmpty(ColumnDisplayName))
		{
			argList.SetParameter("sdwp_FilterByColumnName", string.Empty, ColumnDisplayName);
		}
		else
		{
			argList.SetParameter("sdwp_FilterByColumnName", string.Empty, Column);
		}
		argList.SetParameter("sdwp_FilterByValue", string.Empty, ColumnValue);
		base.ModifyXsltArgumentList(argList);
	}

	private void EmptyQuery()
	{
		ObjectCacheDataSource objectCacheDataSource = DataSource as ObjectCacheDataSource;
		objectCacheDataSource.WebUrl = WebUrl;
		string selectCommand = "<View><Query><Where><Eq><FieldRef Name=\"ID\" /><Value Type=\"Integer\">-1</Value></Eq></Where></Query></View>";
		if (objectCacheDataSource != null)
		{
			objectCacheDataSource.SelectCommand = selectCommand;
		}
		else
		{
			ULS.SendTraceTag(926508917u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "CategoryResultsWebpart: SPDataSource object is null.Query will not be executed.");
		}
	}

	private void EnsureQuery()
	{
		ObjectCacheDataSource objectCacheDataSource = DataSource as ObjectCacheDataSource;
		objectCacheDataSource.WebUrl = WebUrl;
		if (objectCacheDataSource != null)
		{
			ComposeQuery(objectCacheDataSource);
		}
		else
		{
			ULS.SendTraceTag(929593969u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "CategoryResultsWebpart: SPDataSource object is null.Query will not be executed.");
		}
	}

	private void ComposeQuery(ObjectCacheDataSource CacheDataSource)
	{
		if (string.IsNullOrEmpty(QueryOverride))
		{
			ComposeSelectCommandFromOOBQuery(CacheDataSource);
		}
		else
		{
			ComposeSelectCommandFromQueryOveride(CacheDataSource);
		}
	}

	private void ComposeSelectCommandFromQueryOveride(ObjectCacheDataSource CacheDataSource)
	{
		if (!string.IsNullOrEmpty(QueryOverride))
		{
			CacheDataSource.SelectCommand = QueryOverride.Replace("__COLUMN__", Column).Replace("__VALUE__", ColumnValue);
		}
	}

	private void ComposeSelectCommandFromOOBQuery(ObjectCacheDataSource CacheDataSource)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<View>");
		stringBuilder.Append(ViewFields);
		stringBuilder.Append("<Query>");
		if (!string.IsNullOrEmpty(Column) && !string.IsNullOrEmpty(ColumnValue))
		{
			stringBuilder.Append("<Where><Eq><FieldRef Name=\"");
			stringBuilder.Append(HttpEncodingUtility.HtmlAttributeEncode(Column));
			stringBuilder.Append("\"/><Value Type=\"Choice\">");
			stringBuilder.Append(SPHttpUtility.HtmlEncode(ColumnValue));
			stringBuilder.Append("</Value></Eq></Where>");
			if (base.ParameterValues.Collection.ContainsKey("dvt_sortfield") && base.ParameterValues.Collection.ContainsKey("dvt_sortdir"))
			{
				string text = base.ParameterValues.Collection["dvt_sortfield"].ToString();
				string text2 = base.ParameterValues.Collection["dvt_sortdir"].ToString();
				if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(text2))
				{
					bool flag = text2.Equals("asc", StringComparison.OrdinalIgnoreCase);
					stringBuilder.Append("<OrderBy><FieldRef Name=\"");
					stringBuilder.Append(HttpEncodingUtility.HtmlAttributeEncode(text));
					stringBuilder.Append("\" Ascending=\"");
					if (flag)
					{
						stringBuilder.Append("TRUE");
					}
					else
					{
						stringBuilder.Append("FALSE");
					}
					stringBuilder.Append("\"/></OrderBy>");
				}
			}
		}
		stringBuilder.Append("</Query></View>");
		CacheDataSource.SelectCommand = stringBuilder.ToString();
	}
}
