using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Client.TranslationServices;

[ScriptType("SP.Translation.TranslationJobStatus", ServerTypeId = "{a41fff40-2ff3-44e6-9436-b3e3ba60e174}")]
public class TranslationJobStatus : ClientObject
{
	[Remote]
	public int Canceled
	{
		get
		{
			CheckUninitializedProperty("Canceled");
			return (int)base.ObjectData.Properties["Canceled"];
		}
	}

	[Remote]
	public int Count
	{
		get
		{
			CheckUninitializedProperty("Count");
			return (int)base.ObjectData.Properties["Count"];
		}
	}

	[Remote]
	public int Failed
	{
		get
		{
			CheckUninitializedProperty("Failed");
			return (int)base.ObjectData.Properties["Failed"];
		}
	}

	[Remote]
	public int InProgress
	{
		get
		{
			CheckUninitializedProperty("InProgress");
			return (int)base.ObjectData.Properties["InProgress"];
		}
	}

	[Remote]
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
		}
	}

	[Remote]
	public int NotStarted
	{
		get
		{
			CheckUninitializedProperty("NotStarted");
			return (int)base.ObjectData.Properties["NotStarted"];
		}
	}

	[Remote]
	public int Succeeded
	{
		get
		{
			CheckUninitializedProperty("Succeeded");
			return (int)base.ObjectData.Properties["Succeeded"];
		}
	}

	public TranslationJobStatus(ClientRuntimeContext context, Guid jobId)
		: this(context, new ObjectPathConstructor(context, "{a41fff40-2ff3-44e6-9436-b3e3ba60e174}", new object[1] { jobId }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TranslationJobStatus(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Canceled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Canceled"] = reader.ReadInt32();
			break;
		case "Count":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Count"] = reader.ReadInt32();
			break;
		case "Failed":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Failed"] = reader.ReadInt32();
			break;
		case "InProgress":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["InProgress"] = reader.ReadInt32();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "NotStarted":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NotStarted"] = reader.ReadInt32();
			break;
		case "Succeeded":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Succeeded"] = reader.ReadInt32();
			break;
		}
		return flag;
	}

	[Remote]
	public IEnumerable<TranslationItemInfo> GetItems(ItemTypes types)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetItems", new object[1] { types });
		context.AddQuery(clientAction);
		IEnumerable<TranslationItemInfo> enumerable = new List<TranslationItemInfo>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<TranslationItemInfo>((IList<TranslationItemInfo>)enumerable));
		return enumerable;
	}

	[Remote]
	public IEnumerable<TranslationItemInfo> GetAllItems()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetAllItems", null);
		context.AddQuery(clientAction);
		IEnumerable<TranslationItemInfo> enumerable = new List<TranslationItemInfo>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<TranslationItemInfo>((IList<TranslationItemInfo>)enumerable));
		return enumerable;
	}

	[Remote]
	public void Refresh()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Refresh", null);
		context.AddQuery(query);
	}

	[Remote]
	public static IEnumerable<TranslationJobInfo> GetAllActiveJobs(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{a41fff40-2ff3-44e6-9436-b3e3ba60e174}", "GetAllActiveJobs", null);
		context.AddQuery(clientAction);
		IEnumerable<TranslationJobInfo> enumerable = new List<TranslationJobInfo>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<TranslationJobInfo>((IList<TranslationJobInfo>)enumerable));
		return enumerable;
	}

	[Remote]
	public static IEnumerable<TranslationJobInfo> GetAllJobs(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{a41fff40-2ff3-44e6-9436-b3e3ba60e174}", "GetAllJobs", null);
		context.AddQuery(clientAction);
		IEnumerable<TranslationJobInfo> enumerable = new List<TranslationJobInfo>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<TranslationJobInfo>((IList<TranslationJobInfo>)enumerable));
		return enumerable;
	}
}
