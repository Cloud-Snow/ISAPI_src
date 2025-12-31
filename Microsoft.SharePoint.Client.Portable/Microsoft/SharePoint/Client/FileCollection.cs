using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FileCollection", ServerTypeId = "{d367b17c-170b-4691-a1e3-8bccf7686ce4}")]
public class FileCollection : ClientObjectCollection<File>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public FileCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public File GetByUrl(string url)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, File> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByUrl", out var value))
		{
			dictionary = (Dictionary<string, File>)value;
		}
		else
		{
			dictionary = new Dictionary<string, File>();
			base.ObjectData.MethodReturnObjects["GetByUrl"] = dictionary;
		}
		File value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(url, out value2))
		{
			return value2;
		}
		value2 = new File(context, new ObjectPathMethod(context, base.Path, "GetByUrl", new object[1] { url }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[url] = value2;
		}
		return value2;
	}

	[Remote]
	public File Add(FileCreationInformation parameters)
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
				if (parameters.Url == null)
				{
					throw ClientUtility.CreateArgumentNullException("parameters.Url");
				}
				if (parameters.Url != null && !Uri.TryCreate(parameters.Url, UriKind.RelativeOrAbsolute, out var _))
				{
					throw ClientUtility.CreateArgumentException("parameters.Url");
				}
				if (parameters.Url != null && parameters.Url.Length < 1)
				{
					throw ClientUtility.CreateArgumentException("parameters.Url");
				}
			}
		}
		File file = new File(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		file.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(file.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, file);
		context.AddQuery(objectIdentityQuery);
		AddChild(file);
		file.InitFromCreationInformation(parameters);
		return file;
	}

	[Remote]
	public File AddTemplateFile(string urlOfFile, TemplateFileType templateFileType)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (urlOfFile == null)
			{
				throw ClientUtility.CreateArgumentNullException("urlOfFile");
			}
			if (urlOfFile != null && urlOfFile.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("urlOfFile");
			}
			if (templateFileType != TemplateFileType.StandardPage && templateFileType != TemplateFileType.WikiPage && templateFileType != TemplateFileType.FormPage)
			{
				throw ClientUtility.CreateArgumentException("templateFileType");
			}
		}
		File file = new File(context, new ObjectPathMethod(context, base.Path, "AddTemplateFile", new object[2] { urlOfFile, templateFileType }));
		file.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(file.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, file);
		context.AddQuery(objectIdentityQuery);
		AddChild(file);
		return file;
	}
}
