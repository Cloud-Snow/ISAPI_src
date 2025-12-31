using System;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class StaticKpi : Kpi
{
	public override bool SupportsFiltering => false;

	public StaticKpi(SPListItem item)
		: base(item)
	{
	}

	public override KPIConsts.KPIData CalculateKpiData(KpiFilterProvider filterProvider, string multiColumnParameter, string multiColumnParameterValue)
	{
		KPIConsts.KPIData cachedKpiData = GetCachedKpiData();
		cachedKpiData.FormattedGoal = base.ListItem.Fields[new Guid("6E4B3AAD-350D-42fa-BD61-D1DE715B45DB")].GetFieldValueAsText(cachedKpiData.Goal);
		cachedKpiData.FormattedWarning = base.ListItem.Fields[new Guid("E84A049E-230D-4751-8D5C-8F615E968DF2")].GetFieldValueAsText(cachedKpiData.Warning);
		cachedKpiData.FormattedValue = base.ListItem.Fields[new Guid("F0816223-FD98-41f9-AA57-B7F7DB462FAA")].GetFieldValueAsText(cachedKpiData.Value);
		return cachedKpiData;
	}
}
