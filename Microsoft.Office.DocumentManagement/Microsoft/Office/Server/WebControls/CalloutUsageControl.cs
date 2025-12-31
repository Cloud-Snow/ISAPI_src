using System.Collections.Generic;
using System.Web.UI;
using Microsoft.SharePoint;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.WebControls;

internal class CalloutUsageControl : Control, IFormDelegateControlSource
{
	private static void RegisterRequiredStartupScripts(XsltListViewWebPart xlvwp)
	{
		Page page = xlvwp.Page;
		if (page != null)
		{
			ScriptLink.RegisterOnDemand(page, "sp.search.apps.js", localizable: false);
			ScriptLink.RegisterScriptAfterUI(page, "calloutusagecontrolscript.js", localizable: false);
		}
	}

	void IFormDelegateControlSource.OnFormInit(object objOfInterest)
	{
		if (objOfInterest is KeyValuePair<object, object> keyValuePair)
		{
			XsltListViewWebPart xsltListViewWebPart = keyValuePair.Key as XsltListViewWebPart;
			SPSite sPSite = keyValuePair.Value as SPSite;
			if (xsltListViewWebPart != null && sPSite != null)
			{
				RegisterRequiredStartupScripts(xsltListViewWebPart);
			}
		}
	}

	void IFormDelegateControlSource.OnFormSave(object objOfInterest)
	{
	}
}
