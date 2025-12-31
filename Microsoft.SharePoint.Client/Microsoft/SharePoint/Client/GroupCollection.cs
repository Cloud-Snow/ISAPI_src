using System.Collections.Generic;
using System.ComponentModel;
using System.Text.RegularExpressions;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.GroupCollection", ServerTypeId = "{0b9f0e6c-2c15-425e-b0b2-961f78bf1ecf}")]
public class GroupCollection : ClientObjectCollection<Group>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public GroupCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public Group GetByName(string name)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, Group> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByName", out var value))
		{
			dictionary = (Dictionary<string, Group>)value;
		}
		else
		{
			dictionary = new Dictionary<string, Group>();
			base.ObjectData.MethodReturnObjects["GetByName"] = dictionary;
		}
		Group value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(name, out value2))
		{
			return value2;
		}
		value2 = new Group(context, new ObjectPathMethod(context, base.Path, "GetByName", new object[1] { name }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[name] = value2;
		}
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(value2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, value2);
		context.AddQuery(objectIdentityQuery);
		return value2;
	}

	[Remote]
	public Group GetById(int id)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<int, Group> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<int, Group>)value;
		}
		else
		{
			dictionary = new Dictionary<int, Group>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		Group value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(id, out value2))
		{
			return value2;
		}
		value2 = new Group(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { id }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[id] = value2;
		}
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(value2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, value2);
		context.AddQuery(objectIdentityQuery);
		return value2;
	}

	[Remote]
	public Group Add(GroupCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (parameters == null)
			{
				throw ClientUtility.CreateArgumentNullException("parameters");
			}
			if (parameters != null)
			{
				if (parameters.Title == null)
				{
					throw ClientUtility.CreateArgumentNullException("parameters.Title");
				}
				if (parameters.Title != null && parameters.Title.Length == 0)
				{
					throw ClientUtility.CreateArgumentException("parameters.Title");
				}
				if (parameters.Title != null && parameters.Title.Length > 255)
				{
					throw ClientUtility.CreateArgumentException("parameters.Title");
				}
				if (parameters.Title != null && !Regex.Match(parameters.Title, "[^\\s\"/\\\\\\[\\]:|<>+=;,?*'@]+[^\"/\\\\\\[\\]:|<>+=;,?*'@]*").Success)
				{
					throw ClientUtility.CreateArgumentException("parameters.Title");
				}
				if (parameters.Description != null && parameters.Description.Length > 512)
				{
					throw ClientUtility.CreateArgumentException("parameters.Description");
				}
			}
		}
		Group obj = new Group(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		obj.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(obj.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, obj);
		context.AddQuery(objectIdentityQuery);
		AddChild(obj);
		obj.InitFromCreationInformation(parameters);
		return obj;
	}

	[Remote]
	public void RemoveByLoginName(string loginName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "RemoveByLoginName", new object[1] { loginName });
		context.AddQuery(query);
	}

	[Remote]
	public void RemoveById(int id)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "RemoveById", new object[1] { id });
		context.AddQuery(query);
	}

	[Remote]
	public void Remove(Group group)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && group == null)
		{
			throw ClientUtility.CreateArgumentNullException("group");
		}
		ClientAction query = new ClientActionInvokeMethod(this, "Remove", new object[1] { group });
		context.AddQuery(query);
		RemoveChild(group);
	}
}
