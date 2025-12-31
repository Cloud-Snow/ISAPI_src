using System;
using System.Web;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Internal.UI;

internal class QueryRulesPageParametersReader : Microsoft.Office.Server.Search.Administration.PageParametersReader
{
	public const string FilterTypeParameter = "FilterType";

	public const string FilterValueParameter = "FilterValue";

	public const string PublishDateParameter = "PublishDate";

	public const string UserSegmentParameter = "UserSegment";

	public const string CategoryTermSetParameter = "CategoryTermSet";

	public const string CategoryParameter = "Category";

	public const string SourceIdParameter = "SourceId";

	public const string AllSourcesSelectionValue = "all";

	public const string UpgradeValidatedParameter = "Upgraded";

	public Microsoft.Office.Server.Search.Administration.FilterType FilterType { get; set; }

	public string FilterValue { get; set; }

	public string PublishDate { get; set; }

	public string UserSegmentValue { get; set; }

	public string CategoryValue { get; set; }

	public string CategoryTermSetValue { get; set; }

	public Guid? SourceId { get; set; }

	public bool ShowAllSources { get; set; }

	public bool IsUpgradeValidated { get; set; }

	public QueryRulesPageParametersReader(HttpRequest request)
		: base(request)
	{
	}

	private Microsoft.Office.Server.Search.Administration.FilterType GetFilterType(string filterTypeParamValue)
	{
		Microsoft.Office.Server.Search.Administration.FilterType result = Microsoft.Office.Server.Search.Administration.FilterType.None;
		if (string.IsNullOrEmpty(filterTypeParamValue))
		{
			return result;
		}
		if (!Enum.TryParse<Microsoft.Office.Server.Search.Administration.FilterType>(filterTypeParamValue, out result))
		{
			return Microsoft.Office.Server.Search.Administration.FilterType.None;
		}
		return result;
	}

	protected override void InitializeReader()
	{
		base.InitializeReader();
		string filterTypeParamValue = base.Request.QueryString["FilterType"];
		FilterType = GetFilterType(filterTypeParamValue);
		FilterValue = base.Request.QueryString["FilterValue"];
		PublishDate = base.Request.QueryString["PublishDate"];
		UserSegmentValue = base.Request.QueryString["UserSegment"];
		CategoryValue = base.Request.QueryString["Category"];
		CategoryTermSetValue = base.Request.QueryString["CategoryTermSet"];
		ShowAllSources = false;
		string text = base.Request.QueryString["SourceId"];
		SourceId = null;
		if (Guid.TryParse(text, out var result))
		{
			SourceId = result;
		}
		else if (!string.IsNullOrWhiteSpace(text) && text.Equals("all", StringComparison.OrdinalIgnoreCase))
		{
			ShowAllSources = true;
		}
		IsUpgradeValidated = !string.IsNullOrEmpty(base.Request.QueryString["Upgraded"]);
	}
}
