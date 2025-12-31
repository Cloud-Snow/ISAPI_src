using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FileVersionCollection", ServerTypeId = "{3826e282-67a6-4861-88fb-474e8aac897b}")]
public class FileVersionCollection : ClientObjectCollection<FileVersion>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public FileVersionCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public FileVersion GetById(int versionid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<int, FileVersion> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<int, FileVersion>)value;
		}
		else
		{
			dictionary = new Dictionary<int, FileVersion>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		FileVersion value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(versionid, out value2))
		{
			return value2;
		}
		value2 = new FileVersion(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { versionid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[versionid] = value2;
		}
		return value2;
	}

	[Remote]
	public void DeleteByID(int vid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteByID", new object[1] { vid });
		context.AddQuery(query);
	}

	[Remote]
	public void DeleteByLabel(string versionlabel)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (versionlabel == null)
			{
				throw ClientUtility.CreateArgumentNullException("versionlabel");
			}
			if (versionlabel != null && versionlabel.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("versionlabel");
			}
		}
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteByLabel", new object[1] { versionlabel });
		context.AddQuery(query);
	}

	[Remote]
	public void DeleteAll()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteAll", null);
		context.AddQuery(query);
	}

	[Remote]
	public void RestoreByLabel(string versionlabel)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (versionlabel == null)
			{
				throw ClientUtility.CreateArgumentNullException("versionlabel");
			}
			if (versionlabel != null && versionlabel.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("versionlabel");
			}
		}
		ClientAction query = new ClientActionInvokeMethod(this, "RestoreByLabel", new object[1] { versionlabel });
		context.AddQuery(query);
	}
}
