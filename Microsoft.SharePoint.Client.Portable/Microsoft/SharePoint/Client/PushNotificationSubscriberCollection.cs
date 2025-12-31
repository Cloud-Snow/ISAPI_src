using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.PushNotificationSubscriberCollection", ServerTypeId = "{99676b16-b4c9-429a-b3d9-de883c42c4d5}")]
public sealed class PushNotificationSubscriberCollection : ClientObjectCollection<PushNotificationSubscriber>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public PushNotificationSubscriberCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public PushNotificationSubscriber GetByStoreId(string id)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, PushNotificationSubscriber> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByStoreId", out var value))
		{
			dictionary = (Dictionary<string, PushNotificationSubscriber>)value;
		}
		else
		{
			dictionary = new Dictionary<string, PushNotificationSubscriber>();
			base.ObjectData.MethodReturnObjects["GetByStoreId"] = dictionary;
		}
		PushNotificationSubscriber value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(id, out value2))
		{
			return value2;
		}
		value2 = new PushNotificationSubscriber(context, new ObjectPathMethod(context, base.Path, "GetByStoreId", new object[1] { id }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[id] = value2;
		}
		return value2;
	}
}
