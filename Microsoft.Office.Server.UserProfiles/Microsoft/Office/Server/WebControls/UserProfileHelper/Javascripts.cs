using System.Text;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.WebControls.UserProfileHelper;

internal class Javascripts
{
	public static string strSetFocus(string IDtoFocus)
	{
		if (string.IsNullOrEmpty(IDtoFocus))
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder(256);
		stringBuilder.Append("\r\n\t\t\t\t<script language=\"javascript\">\r\n\t\t\t\t\tvar IDtoFocus = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(IDtoFocus) + "';\r\n\t\t\t\t\tvar ItemToFocus = document.getElementById(IDtoFocus);\r\n\t\t\t\t\tif (null != ItemToFocus) ItemToFocus.focus();\r\n\t\t\t\t</script>\r\n\t\t\t");
		return stringBuilder.ToString();
	}
}
