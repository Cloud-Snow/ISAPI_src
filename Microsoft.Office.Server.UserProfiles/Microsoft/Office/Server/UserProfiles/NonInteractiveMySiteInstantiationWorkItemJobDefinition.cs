using System;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles;

internal class NonInteractiveMySiteInstantiationWorkItemJobDefinition : Microsoft.Office.Server.UserProfiles.SiteInstantiationWorkItemJobDefinition
{
	private const string s_jobName = "MySite-Instantiation-Non-Interactive-Request-Queue";

	private static Guid s_nonInteractiveMySiteInstantiationWorkItemType = new Guid("9FD3251E-B81F-45F8-B2B7-044B64418F55");

	public static string JobName => "MySite-Instantiation-Non-Interactive-Request-Queue";

	public override string DisplayName => StringResourceManager.GetString("MySite_InstantiationQueue_NonInteractive");

	public override string Description => StringResourceManager.GetString("MySite_InstantiationQueue_NonInteractive_Description");

	public NonInteractiveMySiteInstantiationWorkItemJobDefinition()
	{
	}

	public NonInteractiveMySiteInstantiationWorkItemJobDefinition(string name, SPWebApplication webApplication)
		: base(name, webApplication)
	{
	}

	public override Guid WorkItemType()
	{
		return GetWorkItemTypeGuid();
	}

	public static Guid GetWorkItemTypeGuid()
	{
		return s_nonInteractiveMySiteInstantiationWorkItemType;
	}
}
