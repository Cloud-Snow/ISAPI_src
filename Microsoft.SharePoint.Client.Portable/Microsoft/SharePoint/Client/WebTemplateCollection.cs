using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.WebTemplateCollection", ServerTypeId = "{15c2ecda-d49e-4fda-97c8-c538a203dfb5}")]
public class WebTemplateCollection : ClientObjectCollection<WebTemplate>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public WebTemplateCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public WebTemplate GetByName(string name)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (name == null)
			{
				throw ClientUtility.CreateArgumentNullException("name");
			}
			if (name != null && name.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("name");
			}
		}
		Dictionary<string, WebTemplate> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByName", out var value))
		{
			dictionary = (Dictionary<string, WebTemplate>)value;
		}
		else
		{
			dictionary = new Dictionary<string, WebTemplate>(StringComparer.OrdinalIgnoreCase);
			base.ObjectData.MethodReturnObjects["GetByName"] = dictionary;
		}
		WebTemplate value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(name, out value2))
		{
			return value2;
		}
		value2 = new WebTemplate(context, new ObjectPathMethod(context, base.Path, "GetByName", new object[1] { name }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[name] = value2;
		}
		return value2;
	}
}
