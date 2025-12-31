using System;
using System.Globalization;
using System.Web.UI;
using Microsoft.SharePoint;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.WebControls;

[Serializable]
public class ServerIncludeScript
{
	public enum Type
	{
		RenderTemplate,
		InLineLayoutScript,
		OnDemandLayoutScript
	}

	public string path;

	public Type type = Type.InLineLayoutScript;

	public ServerIncludeScript()
	{
	}

	public ServerIncludeScript(string path, Type type)
	{
		this.path = path;
		this.type = type;
	}

	public void Register(Page page)
	{
		string text = path;
		if (page == null || string.IsNullOrEmpty(text))
		{
			return;
		}
		string[] array = text.Split('?');
		if (array != null && array.Length > 0)
		{
			text = array[0];
		}
		if (string.IsNullOrEmpty(text) || !text.EndsWith(".js", StringComparison.OrdinalIgnoreCase))
		{
			return;
		}
		if (type == Type.RenderTemplate)
		{
			string ctag = null;
			if (SPContext.Current != null && SPContext.Current.Web != null)
			{
				ctag = SPContext.Current.Web.SiteClientTag.ToString(CultureInfo.InvariantCulture);
			}
			ScriptLink.RegisterScriptAfterUI(page, text, localizable: false, null, ctag);
		}
		else if (type == Type.InLineLayoutScript)
		{
			ScriptLink.RegisterScriptAfterUI(page, text, localizable: false);
		}
		else if (type == Type.OnDemandLayoutScript)
		{
			ScriptLink.RegisterOnDemand(page, text, localizable: false);
		}
	}
}
