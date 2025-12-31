using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.TimeZone", ServerTypeId = "{5519d02c-ce37-4b91-b61d-a1cefe0fc85e}")]
public class TimeZone : ClientObject
{
	[Remote]
	public string Description
	{
		get
		{
			CheckUninitializedProperty("Description");
			return (string)base.ObjectData.Properties["Description"];
		}
	}

	[Remote]
	public int Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (int)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public TimeZoneInformation Information
	{
		get
		{
			CheckUninitializedProperty("Information");
			return (TimeZoneInformation)base.ObjectData.Properties["Information"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TimeZone(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadInt32();
			break;
		case "Information":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Information"] = reader.Read<TimeZoneInformation>();
			break;
		}
		return flag;
	}

	[Remote]
	public ClientResult<DateTime> LocalTimeToUTC(DateTime date)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "LocalTimeToUTC", new object[1] { date });
		context.AddQuery(clientAction);
		ClientResult<DateTime> clientResult = new ClientResult<DateTime>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<DateTime> UTCToLocalTime(DateTime date)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "UTCToLocalTime", new object[1] { date });
		context.AddQuery(clientAction);
		ClientResult<DateTime> clientResult = new ClientResult<DateTime>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
