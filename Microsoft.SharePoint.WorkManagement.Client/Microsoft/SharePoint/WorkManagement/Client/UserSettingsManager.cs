using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.UserSettingsManager", ServerTypeId = "{73b6f1d6-c69c-4787-8413-2bb14d336410}")]
public class UserSettingsManager : ClientObject
{
	public UserSettingsManager(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{73b6f1d6-c69c-4787-8413-2bb14d336410}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public UserSettingsManager(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public LocationClientCollection GetImportantLocations()
	{
		ClientRuntimeContext context = base.Context;
		return new LocationClientCollection(context, new ObjectPathMethod(context, base.Path, "GetImportantLocations", null));
	}

	[Remote]
	public LocationClientCollection GetAllLocations()
	{
		ClientRuntimeContext context = base.Context;
		return new LocationClientCollection(context, new ObjectPathMethod(context, base.Path, "GetAllLocations", null));
	}

	[Remote]
	public LocationClientCollection GetLocations(int[] locationsId)
	{
		ClientRuntimeContext context = base.Context;
		return new LocationClientCollection(context, new ObjectPathMethod(context, base.Path, "GetLocations", new object[1] { locationsId }));
	}

	[Remote]
	public ClientResult<bool> IsExchangeJobPending()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "IsExchangeJobPending", null);
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<ExchangeOptInResult> OptIntoExchangeSync()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "OptIntoExchangeSync", null);
		context.AddQuery(clientAction);
		ClientResult<ExchangeOptInResult> clientResult = new ClientResult<ExchangeOptInResult>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<bool> OptOutOfExchangeSync()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "OptOutOfExchangeSync", null);
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ExchangeUserSyncState GetExchangeSyncInfo()
	{
		ClientRuntimeContext context = base.Context;
		return new ExchangeUserSyncState(context, new ObjectPathMethod(context, base.Path, "GetExchangeSyncInfo", null));
	}

	[Remote]
	public UserSettings GetUserSettings()
	{
		ClientRuntimeContext context = base.Context;
		return new UserSettings(context, new ObjectPathMethod(context, base.Path, "GetUserSettings", null));
	}

	[Remote]
	public void SetUserSettings(UserSettings settings, LocationDisplaySetting[] locationColorUpdates)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetUserSettings", new object[2] { settings, locationColorUpdates });
		context.AddQuery(query);
	}

	[Remote]
	public PersistedProperties GetPersistedProperties()
	{
		ClientRuntimeContext context = base.Context;
		return new PersistedProperties(context, new ObjectPathMethod(context, base.Path, "GetPersistedProperties", null));
	}

	[Remote]
	public void SetPersistedProperties(PersistedProperties persistedProperties)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetPersistedProperties", new object[1] { persistedProperties });
		context.AddQuery(query);
	}
}
