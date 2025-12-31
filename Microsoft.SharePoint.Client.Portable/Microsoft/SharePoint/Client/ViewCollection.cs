using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.ViewCollection", ServerTypeId = "{03c5d7a9-9541-4482-9919-ca0cccf565a0}")]
public class ViewCollection : ClientObjectCollection<View>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public ViewCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public View GetByTitle(string strTitle)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && strTitle == null)
		{
			throw ClientUtility.CreateArgumentNullException("strTitle");
		}
		Dictionary<string, View> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByTitle", out var value))
		{
			dictionary = (Dictionary<string, View>)value;
		}
		else
		{
			dictionary = new Dictionary<string, View>();
			base.ObjectData.MethodReturnObjects["GetByTitle"] = dictionary;
		}
		View value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(strTitle, out value2))
		{
			return value2;
		}
		value2 = new View(context, new ObjectPathMethod(context, base.Path, "GetByTitle", new object[1] { strTitle }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[strTitle] = value2;
		}
		return value2;
	}

	[Remote]
	public View GetById(Guid guidId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, View> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<Guid, View>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, View>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		View value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(guidId, out value2))
		{
			return value2;
		}
		value2 = new View(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { guidId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[guidId] = value2;
		}
		return value2;
	}

	[Remote]
	public View Add(ViewCreationInformation parameters)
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
				if (parameters.Title != null && parameters.Title.Length > 255)
				{
					throw ClientUtility.CreateArgumentException("parameters.Title");
				}
				if (parameters.RowLimit > int.MaxValue)
				{
					throw ClientUtility.CreateArgumentException("parameters.RowLimit");
				}
			}
		}
		View view = new View(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		view.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(view.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, view);
		context.AddQuery(objectIdentityQuery);
		AddChild(view);
		view.InitFromCreationInformation(parameters);
		return view;
	}
}
