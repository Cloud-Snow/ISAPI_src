using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Client.TranslationServices;

public class ScriptTypeFactory : IScriptTypeFactory
{
	public IFromJson CreateObjectFromScriptType(string scriptType, ClientRuntimeContext context)
	{
		if (scriptType == null)
		{
			throw new ArgumentNullException("scriptType");
		}
		return scriptType switch
		{
			"SP.Translation.SyncTranslator" => new SyncTranslator(context, (ObjectPath)null), 
			"SP.Translation.TranslationJob" => new TranslationJob(context, (ObjectPath)null), 
			"SP.Translation.TranslationJobStatus" => new TranslationJobStatus(context, null), 
			"SP.Translation.TranslationItemInfo" => new TranslationItemInfo(), 
			"SP.Translation.TranslationJobInfo" => new TranslationJobInfo(), 
			_ => null, 
		};
	}
}
