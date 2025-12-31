using System;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles;

internal class SecondInteractiveMySiteInstantiationWorkItemJobDefinition : Microsoft.Office.Server.UserProfiles.SiteInstantiationWorkItemJobDefinition
{
	private const string s_jobName = "MySite-Second-Instantiation-Interactive-Request-Queue";

	private static Guid s_secondInteractiveMySiteInstantiationWorkItemType = new Guid("28CAE970-9721-4876-8DFB-E5C049C4A030");

	public static string JobName => "MySite-Second-Instantiation-Interactive-Request-Queue";

	public override string DisplayName => StringResourceManager.GetString("MySite_SecondInstantiationQueue_Interactive");

	public override string Description => StringResourceManager.GetString("MySite_SecondInstantiationQueue_Interactive_Description");

	public SecondInteractiveMySiteInstantiationWorkItemJobDefinition()
	{
	}

	public SecondInteractiveMySiteInstantiationWorkItemJobDefinition(string name, SPWebApplication webApplication)
		: base(name, webApplication)
	{
	}

	public override Guid WorkItemType()
	{
		return GetWorkItemTypeGuid();
	}

	public static Guid GetWorkItemTypeGuid()
	{
		return s_secondInteractiveMySiteInstantiationWorkItemType;
	}
}
