using System;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.WorkManagement.Client;

namespace Microsoft.Server.WorkManagement.Client;

public class ScriptTypeFactory : IScriptTypeFactory
{
	public IFromJson CreateObjectFromScriptType(string scriptType, ClientRuntimeContext context)
	{
		if (scriptType == null)
		{
			throw new ArgumentNullException("scriptType");
		}
		return scriptType switch
		{
			"SP.WorkManagement.OM.BaseSession" => new BaseSession(context, null), 
			"SP.WorkManagement.OM.BooleanCriterion" => new BooleanCriterion(context, null), 
			"SP.WorkManagement.OM.CalloutInfo" => new CalloutInfo(context, null), 
			"SP.WorkManagement.OM.CreateRefreshJobResult" => new CreateRefreshJobResult(context, null), 
			"SP.WorkManagement.OM.CustomAttributeFilter" => new CustomAttributeFilter(context, null), 
			"SP.WorkManagement.OM.DashboardScriptExtensionInfo" => new DashboardScriptExtensionInfo(context, null), 
			"SP.WorkManagement.OM.DashboardScriptExtensionInfoClientCollection" => new DashboardScriptExtensionInfoClientCollection(context, null), 
			"SP.WorkManagement.OM.DateRangeCriterion" => new DateRangeCriterion(context, null), 
			"SP.WorkManagement.OM.ExchangeUserSyncState" => new ExchangeUserSyncState(context, null), 
			"SP.WorkManagement.OM.Location" => new Location(context, null), 
			"SP.WorkManagement.OM.LocationClientCollection" => new LocationClientCollection(context, null), 
			"SP.WorkManagement.OM.LocationDisplaySetting" => new LocationDisplaySetting(context, null), 
			"SP.WorkManagement.OM.LocationFilter" => new LocationFilter(context, null), 
			"SP.WorkManagement.OM.LocationGroupClientCollection" => new LocationGroupClientCollection(context, null), 
			"SP.WorkManagement.OM.LocationOrientedSortableSession" => new LocationOrientedSortableSession(context, null), 
			"SP.WorkManagement.OM.LocationOrientedUserOrderedSession" => new LocationOrientedUserOrderedSession(context, null), 
			"SP.WorkManagement.OM.LocationUpdateResult" => new LocationUpdateResult(context, null), 
			"SP.WorkManagement.OM.LocationUpdateResultClientCollection" => new LocationUpdateResultClientCollection(context, null), 
			"SP.WorkManagement.OM.NameCriterion" => new NameCriterion(context, null), 
			"SP.WorkManagement.OM.NonTaskDataReadResult" => new NonTaskDataReadResult(context, null), 
			"SP.WorkManagement.OM.OrderInfo" => new OrderInfo(context, null), 
			"SP.WorkManagement.OM.PersistedProperties" => new PersistedProperties(context, null), 
			"SP.WorkManagement.OM.ProviderErrorInfo" => new ProviderErrorInfo(context, null), 
			"SP.WorkManagement.OM.ProviderErrorInfoClientCollection" => new ProviderErrorInfoClientCollection(context, null), 
			"SP.WorkManagement.OM.ProviderRefreshStatus" => new ProviderRefreshStatus(context, null), 
			"SP.WorkManagement.OM.ProviderRefreshStatusClientCollection" => new ProviderRefreshStatusClientCollection(context, null), 
			"SP.WorkManagement.OM.RefreshEventInfoClientCollection" => new RefreshEventInfoClientCollection(context, null), 
			"SP.WorkManagement.OM.RefreshHealthInfo" => new RefreshHealthInfo(context, null), 
			"SP.WorkManagement.OM.RefreshHistory" => new RefreshHistory(context, null), 
			"SP.WorkManagement.OM.RefreshResult" => new RefreshResult(context, null), 
			"SP.WorkManagement.OM.SortableSession" => new SortableSession(context, null), 
			"SP.WorkManagement.OM.SortableSessionManager" => new SortableSessionManager(context, null), 
			"SP.WorkManagement.OM.SortableTaskQuery" => new SortableTaskQuery(context, null), 
			"SP.WorkManagement.OM.Task" => new Task(context, null), 
			"SP.WorkManagement.OM.TaskClientCollection" => new TaskClientCollection(context, null), 
			"SP.WorkManagement.OM.TaskFilter" => new TaskFilter(context, null), 
			"SP.WorkManagement.OM.TaskQuery" => new TaskQuery(context, null), 
			"SP.WorkManagement.OM.TaskQueryByLocationResult" => new TaskQueryByLocationResult(context, null), 
			"SP.WorkManagement.OM.TaskQueryResult" => new TaskQueryResult(context, null), 
			"SP.WorkManagement.OM.TaskRefreshResult" => new TaskRefreshResult(context, null), 
			"SP.WorkManagement.OM.TaskWriteResult" => new TaskWriteResult(context, null), 
			"SP.WorkManagement.OM.UserOrderedSession" => new UserOrderedSession(context, null), 
			"SP.WorkManagement.OM.UserOrderedSessionManager" => new UserOrderedSessionManager(context, null), 
			"SP.WorkManagement.OM.UserSettings" => new UserSettings(context, null), 
			"SP.WorkManagement.OM.UserSettingsManager" => new UserSettingsManager(context, null), 
			"SP.WorkManagement.OM.ViewSelectionInfo" => new ViewSelectionInfo(context, null), 
			_ => null, 
		};
	}
}
