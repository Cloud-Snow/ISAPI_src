namespace Microsoft.SharePoint.Client;

public interface IScriptTypeFactory
{
	IFromJson CreateObjectFromScriptType(string scriptTypeName, ClientRuntimeContext context);
}
