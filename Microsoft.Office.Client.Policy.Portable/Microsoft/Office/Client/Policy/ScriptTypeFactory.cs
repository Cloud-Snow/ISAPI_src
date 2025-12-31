using System;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Discovery;
using Microsoft.SharePoint.Client.InformationPolicy;

namespace Microsoft.Office.Client.Policy;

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
			"SP.Discovery.Case" => new Case(context, (ObjectPath)null), 
			"SP.Discovery.Export" => new Export(context, (ObjectPath)null), 
			"SP.InformationPolicy.ProjectPolicy" => new ProjectPolicy(context, null), 
			_ => null, 
		};
	}
}
