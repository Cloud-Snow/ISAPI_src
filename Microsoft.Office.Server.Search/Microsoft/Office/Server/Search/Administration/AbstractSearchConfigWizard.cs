using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Administration;

internal abstract class AbstractSearchConfigWizard
{
	internal abstract Guid SearchAppGuid { get; }

	internal abstract SearchServiceApplication SearchApplication { get; set; }

	internal abstract string SearchAppName { get; }

	internal abstract void UpdateSearchService();

	internal abstract SearchServiceApplication ProvisionSearchServiceApplication();

	internal abstract void UpdateProperties();

	internal abstract Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard GetFarmSearchConfigWizard();

	internal abstract List<Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId> GetSearchConfigurationActionList();

	internal abstract void SetProvisionStartingTime(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId stageId, DateTime provisionStartingTime);

	internal abstract DateTime GetProvisionStartingTime(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId stageId);

	internal abstract void SetProvisionTime(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId stageId, TimeSpan provisionTime);
}
