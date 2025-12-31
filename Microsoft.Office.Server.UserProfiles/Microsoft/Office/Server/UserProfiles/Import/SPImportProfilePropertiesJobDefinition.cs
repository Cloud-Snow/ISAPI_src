using System;
using System.Globalization;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles.Import;

internal class SPImportProfilePropertiesJobDefinition : SPWorkItemJobDefinition
{
	private const string JOB_NAME = "job-import-profile-properties";

	internal static readonly Guid WORK_ITEM_TYPE = new Guid("E5128C3A-68DD-45B9-8289-2D64F8367F3A");

	public override string DisplayName => SPResource.GetString(CultureInfo.CurrentUICulture, "SPImportProfilePropertiesJobDefinitionTimerJobTitle");

	public override string Description => SPResource.GetString(CultureInfo.CurrentUICulture, "SPImportProfilePropertiesJobDefinitionTimerJobDescription");

	public override bool AutoDeleteWorkItemWhenException => false;

	public SPImportProfilePropertiesJobDefinition()
	{
	}

	public SPImportProfilePropertiesJobDefinition(SPWebApplication webApplication)
		: base("job-import-profile-properties", webApplication, SPJobLockType.ContentDatabase)
	{
	}

	public override Guid WorkItemType()
	{
		return WORK_ITEM_TYPE;
	}

	protected override bool ProcessWorkItem(SPContentDatabase contentDatabase, SPWorkItemCollection workItems, SPWorkItem workItem, SPJobState jobState)
	{
		return false;
	}
}
