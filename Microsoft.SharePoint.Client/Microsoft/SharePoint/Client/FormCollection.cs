using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FormCollection", ServerTypeId = "{078611ea-ce4d-45c0-9b7a-d4b1b46cc327}")]
public class FormCollection : ClientObjectCollection<Form>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public FormCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public Form GetByPageType(PageType formType)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<PageType, Form> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByPageType", out var value))
		{
			dictionary = (Dictionary<PageType, Form>)value;
		}
		else
		{
			dictionary = new Dictionary<PageType, Form>();
			base.ObjectData.MethodReturnObjects["GetByPageType"] = dictionary;
		}
		Form value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(formType, out value2))
		{
			return value2;
		}
		value2 = new Form(context, new ObjectPathMethod(context, base.Path, "GetByPageType", new object[1] { formType }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[formType] = value2;
		}
		return value2;
	}

	[Remote]
	public Form GetById(Guid id)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, Form> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<Guid, Form>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, Form>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		Form value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(id, out value2))
		{
			return value2;
		}
		value2 = new Form(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { id }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[id] = value2;
		}
		return value2;
	}
}
