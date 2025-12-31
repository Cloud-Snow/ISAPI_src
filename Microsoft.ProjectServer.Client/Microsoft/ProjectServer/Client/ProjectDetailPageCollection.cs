using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.ProjectDetailPageCollection", ServerTypeId = "{acf943a6-9c79-41d4-b4c8-e212be3a5cd1}")]
public class ProjectDetailPageCollection : ClientObjectCollection<ProjectDetailPage>
{
	[Remote]
	public List List
	{
		get
		{
			List list;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("List", out var value))
			{
				list = (List)value;
			}
			else
			{
				list = new List(base.Context, new ObjectPathProperty(base.Context, base.Path, "List"));
				base.ObjectData.ClientObjectProperties["List"] = list;
			}
			return list;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ProjectDetailPageCollection(ClientRuntimeContext context, ObjectPath objectPath)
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
		string text;
		if ((text = peekedName) != null && text == "List")
		{
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("List", List, reader);
			List.FromJson(reader);
		}
		return flag;
	}

	[Remote]
	public ProjectDetailPage GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, ProjectDetailPage> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, ProjectDetailPage>)value;
		}
		else
		{
			dictionary = new Dictionary<string, ProjectDetailPage>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		ProjectDetailPage value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new ProjectDetailPage(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public ProjectDetailPage GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, ProjectDetailPage> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, ProjectDetailPage>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, ProjectDetailPage>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		ProjectDetailPage value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new ProjectDetailPage(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}
}
