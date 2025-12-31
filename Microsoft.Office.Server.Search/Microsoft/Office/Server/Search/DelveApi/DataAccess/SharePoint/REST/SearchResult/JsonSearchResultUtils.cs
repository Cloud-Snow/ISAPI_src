using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using Microsoft.Office.Server.Diagnostics;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult;

internal static class JsonSearchResultUtils
{
	private static readonly DataContractJsonSerializer Serializer = new DataContractJsonSerializer(typeof(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonResponseWrapper<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonSearchResultWrapper>));

	public static Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonSearchResult UnwrapResponseStream(this Stream stream)
	{
		try
		{
			stream.StripUtf8Bom();
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonResponseWrapper<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonSearchResultWrapper> jsonResponseWrapper = (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonResponseWrapper<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonSearchResultWrapper>)Serializer.ReadObject(stream);
			if (jsonResponseWrapper != null)
			{
				Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonSearchResultWrapper d = jsonResponseWrapper.D;
				if (d != null)
				{
					return d.postquery ?? d.query;
				}
			}
		}
		catch (SerializationException ex)
		{
			ULS.SendTraceTag(7123462u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed to parse search result: {0}", ex.Message);
		}
		return null;
	}

	public static bool TryParseErrorCodeAndMessageFromJsonError(string content, out string errorCode, out string errorMessage)
	{
		errorCode = null;
		errorMessage = null;
		try
		{
			JObject jObject = JObject.Parse(content);
			if (jObject.GetValue("error") is JObject jObject2)
			{
				JToken value = jObject2.GetValue("code");
				if (value != null && jObject2.GetValue("message") is JObject jObject3)
				{
					JToken value2 = jObject3.GetValue("value");
					if (value2 != null)
					{
						errorCode = value.ToString();
						errorMessage = value2.ToString();
						return true;
					}
				}
			}
		}
		catch (JsonException)
		{
		}
		return false;
	}

	private static void StripUtf8Bom(this Stream stream)
	{
		if (239 != stream.ReadByte() || 187 != stream.ReadByte() || 191 != stream.ReadByte())
		{
			stream.Position = 0L;
		}
	}
}
