using System.Linq;
using System.Web;
using Microsoft.Office.Server.Search.DelveApi.Utils;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

internal sealed class FlightConfiguration
{
	private readonly HttpContext context;

	public FlightConfiguration(HttpContext context)
	{
		this.context = context;
	}

	public bool IsFlightEnabled(ExpFeatureId featureId)
	{
		return GetFlightsFromQueryString()?.Contains(featureId.ToString()) ?? VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, featureId);
	}

	private string[] GetFlightsFromQueryString()
	{
		string text = context.Request.QueryString["flights"];
		if (text == null)
		{
			return null;
		}
		return Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.ConvertQueryStringParameterToArray(text);
	}
}
