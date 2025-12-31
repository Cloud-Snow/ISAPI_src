using System;
using Microsoft.SharePoint.Client.DocumentSet;
using Microsoft.SharePoint.Client.Video;

namespace Microsoft.SharePoint.Client.DocumentManagement;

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
			"SP.DocumentSet.AllowedContentTypeCollection" => new AllowedContentTypeCollection(context, null), 
			"SP.DocumentSet.DefaultDocument" => new DefaultDocument(context, null), 
			"SP.DocumentSet.DefaultDocumentCollection" => new DefaultDocumentCollection(context, null), 
			"SP.DocumentSet.DocumentSet" => new Microsoft.SharePoint.Client.DocumentSet.DocumentSet(context, null), 
			"SP.DocumentSet.DocumentSetTemplate" => new DocumentSetTemplate(context, null), 
			"SP.DocumentSet.SharedFieldCollection" => new SharedFieldCollection(context, null), 
			"SP.Video.VideoSet" => new VideoSet(context, null), 
			"SP.DocumentSet.WelcomePageFieldCollection" => new WelcomePageFieldCollection(context, null), 
			"SP.Video.EmbedCodeConfiguration" => new EmbedCodeConfiguration(), 
			_ => null, 
		};
	}
}
