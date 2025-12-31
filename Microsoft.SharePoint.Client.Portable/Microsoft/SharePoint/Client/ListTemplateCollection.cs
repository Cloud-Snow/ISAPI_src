using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.ListTemplateCollection", ServerTypeId = "{23748d10-16a1-4946-a38b-98fdec0e0ec8}")]
public class ListTemplateCollection : ClientObjectCollection<ListTemplate>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public ListTemplateCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public ListTemplate GetByName(string name)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, ListTemplate> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByName", out var value))
		{
			dictionary = (Dictionary<string, ListTemplate>)value;
		}
		else
		{
			dictionary = new Dictionary<string, ListTemplate>();
			base.ObjectData.MethodReturnObjects["GetByName"] = dictionary;
		}
		ListTemplate value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(name, out value2))
		{
			return value2;
		}
		value2 = new ListTemplate(context, new ObjectPathMethod(context, base.Path, "GetByName", new object[1] { name }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[name] = value2;
		}
		return value2;
	}
}
