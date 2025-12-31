using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Client.TranslationServices;

[ScriptType("SP.Translation.TranslationJob", ServerTypeId = "{c85774be-554a-4c27-9b0c-a34ab1c86b0d}")]
public class TranslationJob : ClientObject
{
	[Remote]
	public Guid JobId
	{
		get
		{
			CheckUninitializedProperty("JobId");
			return (Guid)base.ObjectData.Properties["JobId"];
		}
	}

	[Remote]
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
		}
		set
		{
			base.ObjectData.Properties["Name"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Name", value));
			}
		}
	}

	[Remote]
	public SaveBehavior OutputSaveBehavior
	{
		get
		{
			CheckUninitializedProperty("OutputSaveBehavior");
			return (SaveBehavior)base.ObjectData.Properties["OutputSaveBehavior"];
		}
		set
		{
			base.ObjectData.Properties["OutputSaveBehavior"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "OutputSaveBehavior", value));
			}
		}
	}

	public TranslationJob(ClientRuntimeContext context, string targetLanguage)
		: this(context, new ObjectPathConstructor(context, "{c85774be-554a-4c27-9b0c-a34ab1c86b0d}", new object[1] { targetLanguage }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TranslationJob(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "JobId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["JobId"] = reader.ReadGuid();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "OutputSaveBehavior":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OutputSaveBehavior"] = reader.ReadEnum<SaveBehavior>();
			break;
		}
		return flag;
	}

	[Remote]
	public static ClientResult<bool> IsServiceEnabled(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{c85774be-554a-4c27-9b0c-a34ab1c86b0d}", "IsServiceEnabled", null);
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void AddFile(string inputFile, string outputFile)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "AddFile", new object[2] { inputFile, outputFile });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<bool> AddFolder(Folder inputFolder, Folder outputFolder, bool recursion)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "AddFolder", new object[3] { inputFolder, outputFolder, recursion });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<bool> AddLibrary(List inputList, List outputList)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "AddLibrary", new object[2] { inputList, outputList });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void Start()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Start", null);
		context.AddQuery(query);
	}

	[Remote]
	public static void CancelJob(ClientRuntimeContext context, Guid jobId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{c85774be-554a-4c27-9b0c-a34ab1c86b0d}", "CancelJob", new object[1] { jobId });
		context.AddQuery(query);
	}

	[Remote]
	public static IEnumerable<string> EnumerateSupportedFileExtensions(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{c85774be-554a-4c27-9b0c-a34ab1c86b0d}", "EnumerateSupportedFileExtensions", null);
		context.AddQuery(clientAction);
		IEnumerable<string> enumerable = new List<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<string>((IList<string>)enumerable));
		return enumerable;
	}

	[Remote]
	public static ClientResult<bool> IsFileExtensionSupported(ClientRuntimeContext context, string extension)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{c85774be-554a-4c27-9b0c-a34ab1c86b0d}", "IsFileExtensionSupported", new object[1] { extension });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<int> GetMaximumFileSize(ClientRuntimeContext context, string extension)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{c85774be-554a-4c27-9b0c-a34ab1c86b0d}", "GetMaximumFileSize", new object[1] { extension });
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static IEnumerable<string> EnumerateSupportedLanguages(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{c85774be-554a-4c27-9b0c-a34ab1c86b0d}", "EnumerateSupportedLanguages", null);
		context.AddQuery(clientAction);
		IEnumerable<string> enumerable = new List<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<string>((IList<string>)enumerable));
		return enumerable;
	}

	[Remote]
	public static ClientResult<bool> IsLanguageSupported(ClientRuntimeContext context, string language)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{c85774be-554a-4c27-9b0c-a34ab1c86b0d}", "IsLanguageSupported", new object[1] { language });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
