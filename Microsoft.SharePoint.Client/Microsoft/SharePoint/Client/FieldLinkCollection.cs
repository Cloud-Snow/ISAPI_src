using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FieldLinkCollection", ServerTypeId = "{6d87e76a-b8a8-4634-8170-082b1d454bfd}")]
public class FieldLinkCollection : ClientObjectCollection<FieldLink>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public FieldLinkCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public FieldLink GetById(Guid id)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, FieldLink> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<Guid, FieldLink>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, FieldLink>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		FieldLink value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(id, out value2))
		{
			return value2;
		}
		value2 = new FieldLink(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { id }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[id] = value2;
		}
		return value2;
	}

	[Remote]
	public FieldLink Add(FieldLinkCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (parameters == null)
			{
				throw ClientUtility.CreateArgumentNullException("parameters");
			}
			if (parameters != null && parameters.Field == null)
			{
				throw ClientUtility.CreateArgumentNullException("parameters.Field");
			}
		}
		FieldLink fieldLink = new FieldLink(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		fieldLink.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(fieldLink.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, fieldLink);
		context.AddQuery(objectIdentityQuery);
		AddChild(fieldLink);
		fieldLink.InitFromCreationInformation(parameters);
		return fieldLink;
	}

	[Remote]
	public void Reorder(string[] internalNames)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Reorder", new object[1] { internalNames });
		context.AddQuery(query);
	}
}
