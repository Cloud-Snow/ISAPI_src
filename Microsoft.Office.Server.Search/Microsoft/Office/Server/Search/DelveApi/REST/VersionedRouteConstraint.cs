using System.Collections.Generic;
using System.Net;
using System.Net.Http;
using System.Text.RegularExpressions;
using System.Web.Http;
using System.Web.Http.Routing;

namespace Microsoft.Office.Server.Search.DelveApi.REST;

public class VersionedRouteConstraint : IHttpRouteConstraint
{
	private static readonly Regex VersionPattern = new Regex("^[v|V]\\d+$", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);

	private static readonly Regex OnlyNumbersPattern = new Regex("[^\\d]", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);

	public bool Match(HttpRequestMessage request, IHttpRoute route, string parameterName, IDictionary<string, object> values, HttpRouteDirection routeDirection)
	{
		if (values.ContainsKey("version"))
		{
			if (!(values["version"] is string input) || !VersionPattern.IsMatch(input))
			{
				return false;
			}
			string s = OnlyNumbersPattern.Replace(input, string.Empty);
			if (!int.TryParse(s, out var result))
			{
				HttpResponseMessage response = request.CreateExceptionResponseMessage(HttpStatusCode.BadRequest, "Incorrect API version format", Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.IncorrectApiVersionFormat);
				throw new HttpResponseException(response);
			}
			if (result < 1 || result > 1)
			{
				HttpResponseMessage response2 = request.CreateExceptionResponseMessage(HttpStatusCode.NotAcceptable, "Unsupported version requested.", Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UnsupportedVersionRequested);
				throw new HttpResponseException(response2);
			}
			values["version"] = result;
		}
		return true;
	}
}
