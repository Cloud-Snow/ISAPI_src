using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WorkflowUtil;

namespace Microsoft.Office.Workflow.Utility;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class Form
{
	private Form()
	{
	}

	public static Hashtable XmlToHashtable(string xml)
	{
		return Microsoft.SharePoint.WorkflowUtil.XmlUtil.XmlToHashtable(xml);
	}
}
