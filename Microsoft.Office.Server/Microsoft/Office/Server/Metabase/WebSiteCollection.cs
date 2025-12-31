using System;
using System.Collections.Generic;
using System.Globalization;

namespace Microsoft.Office.Server.Metabase;

internal sealed class WebSiteCollection : MetabaseObjectCollection<WebSite>
{
	public WebSite this[long siteId] => base[siteId.ToString(CultureInfo.InvariantCulture.NumberFormat)];

	internal WebSiteCollection(MetabasePath containerPath)
		: base(containerPath, "IIsWebServer")
	{
	}

	public override WebSite Add(string serverComment)
	{
		if (serverComment == null)
		{
			throw new ArgumentNullException("serverComment");
		}
		WebSite webSite = base.Add(GetNewSiteID(serverComment));
		webSite.VirtualDirectories.Add("root");
		webSite.ServerComment = serverComment;
		webSite.Update();
		return webSite;
	}

	public void Remove(long siteId)
	{
		base.Remove(siteId.ToString(CultureInfo.InvariantCulture.NumberFormat));
	}

	public WebSite Find(string serverComment)
	{
		WebSite result = null;
		using (IEnumerator<WebSite> enumerator = GetEnumerator())
		{
			while (enumerator.MoveNext())
			{
				WebSite current = enumerator.Current;
				if (string.Compare(serverComment, current.ServerComment, StringComparison.OrdinalIgnoreCase) == 0)
				{
					result = current;
					break;
				}
				current.Dispose();
			}
		}
		return result;
	}

	private string GetNewSiteID(string serverComment)
	{
		int num = serverComment.GetHashCode();
		checked
		{
			if (0 > num)
			{
				num *= -1;
			}
			for (long num2 = num; num2 < long.MaxValue; num2++)
			{
				string text = num2.ToString(CultureInfo.InvariantCulture.NumberFormat);
				if (!base.Contains(text))
				{
					return text;
				}
			}
			throw new InvalidOperationException();
		}
	}
}
