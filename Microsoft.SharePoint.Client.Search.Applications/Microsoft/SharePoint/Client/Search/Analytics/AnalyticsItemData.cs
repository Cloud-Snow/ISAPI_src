using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.Analytics;

[ScriptType("Microsoft.SharePoint.Client.Search.Analytics.AnalyticsItemData", ServerTypeId = "{b8c478a6-a4cd-474d-803a-a002e185ee46}")]
public class AnalyticsItemData : ClientObject
{
	[Remote]
	public DateTime LastProcessingTime
	{
		get
		{
			CheckUninitializedProperty("LastProcessingTime");
			return (DateTime)base.ObjectData.Properties["LastProcessingTime"];
		}
	}

	[Remote]
	public int TotalHits
	{
		get
		{
			CheckUninitializedProperty("TotalHits");
			return (int)base.ObjectData.Properties["TotalHits"];
		}
	}

	[Remote]
	public int TotalUniqueUsers
	{
		get
		{
			CheckUninitializedProperty("TotalUniqueUsers");
			return (int)base.ObjectData.Properties["TotalUniqueUsers"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public AnalyticsItemData(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "LastProcessingTime":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastProcessingTime"] = reader.ReadDateTime();
			break;
		case "TotalHits":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalHits"] = reader.ReadInt32();
			break;
		case "TotalUniqueUsers":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalUniqueUsers"] = reader.ReadInt32();
			break;
		}
		return flag;
	}

	[Remote]
	public virtual ClientResult<int> GetHitCountForDay(DateTime day)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetHitCountForDay", new object[1] { day });
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual ClientResult<int> GetUniqueUsersCountForDay(DateTime day)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetUniqueUsersCountForDay", new object[1] { day });
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual ClientResult<int> GetHitCountForMonth(DateTime month)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetHitCountForMonth", new object[1] { month });
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual ClientResult<int> GetUniqueUsersCountForMonth(DateTime month)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetUniqueUsersCountForMonth", new object[1] { month });
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
