using System;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles;

internal class InteractiveMySiteInstantiationWorkItemJobDefinition : Microsoft.Office.Server.UserProfiles.SiteInstantiationWorkItemJobDefinition
{
	private const string s_jobName = "MySite-Instantiation-Interactive-Request-Queue";

	private static Guid s_interactiveMySiteInstantiationWorkItemType = new Guid("E94A6CAA-B0F5-4897-B489-585CA50C7803");

	public static string JobName => "MySite-Instantiation-Interactive-Request-Queue";

	public override string DisplayName => StringResourceManager.GetString("MySite_InstantiationQueue_Interactive");

	public override string Description => StringResourceManager.GetString("MySite_InstantiationQueue_Interactive_Description");

	public InteractiveMySiteInstantiationWorkItemJobDefinition()
	{
	}

	public InteractiveMySiteInstantiationWorkItemJobDefinition(string name, SPWebApplication webApplication)
		: base(name, webApplication)
	{
	}

	public override Guid WorkItemType()
	{
		return GetWorkItemTypeGuid();
	}

	public static Guid GetWorkItemTypeGuid()
	{
		return s_interactiveMySiteInstantiationWorkItemType;
	}
}
