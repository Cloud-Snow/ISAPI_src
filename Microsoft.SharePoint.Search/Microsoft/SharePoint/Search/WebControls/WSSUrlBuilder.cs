using System.Collections.Specialized;
using System.Text;
using System.Web;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Search.WebControls;

internal class WSSUrlBuilder : IUrlBuilder
{
	private string m_strPageBaseURL;

	private NameValueCollection m_nvcolParams = new NameValueCollection();

	public string URL
	{
		get
		{
			string arg = "?";
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append(m_strPageBaseURL);
			foreach (string key in m_nvcolParams.Keys)
			{
				stringBuilder.Append($"{arg}{SPHttpUtility.UrlKeyValueEncode(key)}={SPHttpUtility.UrlKeyValueEncode(m_nvcolParams[key])}");
				arg = "&";
			}
			return stringBuilder.ToString();
		}
	}

	public WSSUrlBuilder(string url)
	{
		m_strPageBaseURL = url;
	}

	public string GetParam(string str)
	{
		if (HttpContext.Current != null)
		{
			return HttpContext.Current.Request.QueryString[str];
		}
		return null;
	}

	public void CopyAllParams()
	{
		foreach (string item in HttpContext.Current.Request.QueryString)
		{
			SetParam(item, HttpContext.Current.Request.QueryString[item]);
		}
	}

	public void RemoveParam(string str)
	{
		if (m_nvcolParams[str] != null)
		{
			m_nvcolParams.Remove(str);
		}
	}

	public void SetParam(string name, string val)
	{
		if (val.Length < 2048)
		{
			m_nvcolParams[name] = val;
		}
	}
}
