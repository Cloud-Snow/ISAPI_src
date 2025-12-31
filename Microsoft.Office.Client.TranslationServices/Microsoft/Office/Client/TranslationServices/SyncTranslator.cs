using System.ComponentModel;
using System.IO;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Client.TranslationServices;

[ScriptType("SP.Translation.SyncTranslator", ServerTypeId = "{5286f36c-929c-49d8-bf42-39effc672aaf}")]
public class SyncTranslator : ClientObject
{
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

	public SyncTranslator(ClientRuntimeContext context, string targetLanguage)
		: this(context, new ObjectPathConstructor(context, "{5286f36c-929c-49d8-bf42-39effc672aaf}", new object[1] { targetLanguage }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SyncTranslator(ClientRuntimeContext context, ObjectPath objectPath)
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
		string text;
		if ((text = peekedName) != null && text == "OutputSaveBehavior")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OutputSaveBehavior"] = reader.ReadEnum<SaveBehavior>();
		}
		return flag;
	}

	[Remote]
	public ClientResult<TranslationItemInfo> Translate(string inputFile, string outputFile)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Translate", new object[2] { inputFile, outputFile });
		context.AddQuery(clientAction);
		ClientResult<TranslationItemInfo> clientResult = new ClientResult<TranslationItemInfo>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<Stream> TranslateStream(Stream inputFile, string fileExtension)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "TranslateStream", new object[2] { inputFile, fileExtension });
		context.AddQuery(clientAction);
		ClientResult<Stream> clientResult = new ClientResult<Stream>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
