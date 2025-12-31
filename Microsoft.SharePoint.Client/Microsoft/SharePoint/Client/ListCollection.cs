using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.ListCollection", ServerTypeId = "{1e78b736-61f0-441c-a785-10fc25387c8d}")]
public class ListCollection : ClientObjectCollection<List>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public ListCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public List GetByTitle(string title)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (title == null)
			{
				throw ClientUtility.CreateArgumentNullException("title");
			}
			if (title != null && title.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("title");
			}
			if (title != null && title.Length > 255)
			{
				throw ClientUtility.CreateArgumentException("title");
			}
		}
		Dictionary<string, List> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByTitle", out var value))
		{
			dictionary = (Dictionary<string, List>)value;
		}
		else
		{
			dictionary = new Dictionary<string, List>(StringComparer.OrdinalIgnoreCase);
			base.ObjectData.MethodReturnObjects["GetByTitle"] = dictionary;
		}
		List value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(title, out value2))
		{
			return value2;
		}
		value2 = new List(context, new ObjectPathMethod(context, base.Path, "GetByTitle", new object[1] { title }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[title] = value2;
		}
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(value2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, value2);
		context.AddQuery(objectIdentityQuery);
		return value2;
	}

	[Remote]
	public List GetById(Guid id)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, List> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<Guid, List>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, List>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		List value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(id, out value2))
		{
			return value2;
		}
		value2 = new List(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { id }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[id] = value2;
		}
		return value2;
	}

	[Remote]
	public List Add(ListCreationInformation parameters)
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
				if (parameters.Title != null && parameters.Title.Length > 255)
				{
					throw ClientUtility.CreateArgumentException("parameters.Title");
				}
			}
		}
		List list = new List(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		list.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(list.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, list);
		context.AddQuery(objectIdentityQuery);
		AddChild(list);
		list.InitFromCreationInformation(parameters);
		return list;
	}

	[Remote]
	public List EnsureSitePagesLibrary()
	{
		ClientRuntimeContext context = base.Context;
		List list = new List(context, new ObjectPathMethod(context, base.Path, "EnsureSitePagesLibrary", null));
		list.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(list.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, list);
		context.AddQuery(objectIdentityQuery);
		return list;
	}

	[Remote]
	public List EnsureSiteAssetsLibrary()
	{
		ClientRuntimeContext context = base.Context;
		List list = new List(context, new ObjectPathMethod(context, base.Path, "EnsureSiteAssetsLibrary", null));
		list.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(list.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, list);
		context.AddQuery(objectIdentityQuery);
		return list;
	}
}
