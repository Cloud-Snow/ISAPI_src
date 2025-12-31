using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FolderCollection", ServerTypeId = "{b6b425aa-9e17-4205-a4aa-b82c2c3f884d}")]
public class FolderCollection : ClientObjectCollection<Folder>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public FolderCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public Folder GetByUrl(string url)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, Folder> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByUrl", out var value))
		{
			dictionary = (Dictionary<string, Folder>)value;
		}
		else
		{
			dictionary = new Dictionary<string, Folder>();
			base.ObjectData.MethodReturnObjects["GetByUrl"] = dictionary;
		}
		Folder value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(url, out value2))
		{
			return value2;
		}
		value2 = new Folder(context, new ObjectPathMethod(context, base.Path, "GetByUrl", new object[1] { url }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[url] = value2;
		}
		return value2;
	}

	[Remote]
	public Folder Add(string url)
	{
		ClientRuntimeContext context = base.Context;
		Folder folder = new Folder(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { url }));
		folder.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(folder.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, folder);
		context.AddQuery(objectIdentityQuery);
		AddChild(folder);
		return folder;
	}

	[Remote]
	public Folder AddWithOverwrite(string url, bool overwrite)
	{
		ClientRuntimeContext context = base.Context;
		Folder folder = new Folder(context, new ObjectPathMethod(context, base.Path, "AddWithOverwrite", new object[2] { url, overwrite }));
		folder.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(folder.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, folder);
		context.AddQuery(objectIdentityQuery);
		AddChild(folder);
		return folder;
	}
}
