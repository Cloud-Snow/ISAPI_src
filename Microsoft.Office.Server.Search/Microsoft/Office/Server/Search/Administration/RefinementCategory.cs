using System;

namespace Microsoft.Office.Server.Search.Administration;

[Serializable]
public class RefinementCategory
{
	public string n;

	public string[] t;

	public override string ToString()
	{
		string result = "";
		if (t != null && t.Length > 0)
		{
			result = ((t.Length != 1) ? (n + ":or(" + string.Join(",", t) + ")") : (n + ":" + t[0]));
		}
		return result;
	}
}
