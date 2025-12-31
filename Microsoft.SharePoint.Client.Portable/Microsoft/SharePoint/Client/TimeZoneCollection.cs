using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.TimeZoneCollection", ServerTypeId = "{117cbf47-7e74-4165-b26b-c24180ab2095}")]
public class TimeZoneCollection : ClientObjectCollection<TimeZone>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public TimeZoneCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public TimeZone GetById(int id)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<int, TimeZone> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<int, TimeZone>)value;
		}
		else
		{
			dictionary = new Dictionary<int, TimeZone>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		TimeZone value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(id, out value2))
		{
			return value2;
		}
		value2 = new TimeZone(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { id }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[id] = value2;
		}
		return value2;
	}
}
