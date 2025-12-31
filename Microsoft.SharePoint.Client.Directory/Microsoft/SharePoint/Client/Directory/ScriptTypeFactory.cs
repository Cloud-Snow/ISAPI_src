using System;
using System.Diagnostics.CodeAnalysis;
using Microsoft.SharePoint.Client.DirectoryInterface;

namespace Microsoft.SharePoint.Client.Directory;

public class ScriptTypeFactory : IScriptTypeFactory
{
	[SuppressMessage("Microsoft.Maintainability", "CA1502:AvoidExcessiveComplexity")]
	public IFromJson CreateObjectFromScriptType(string scriptType, ClientRuntimeContext context)
	{
		if (scriptType == null)
		{
			throw new ArgumentNullException("scriptType");
		}
		return scriptType switch
		{
			"SP.Directory.Conversation" => new Conversation(context, null), 
			"SP.Directory.DirectorySession" => new DirectorySession(context, null), 
			"SP.Directory.Group" => new Microsoft.SharePoint.Client.DirectoryInterface.Group(context, null), 
			"SP.Directory.GroupAndUserStatus" => new GroupAndUserStatus(context, null), 
			"SP.Directory.GroupCollection" => new Microsoft.SharePoint.Client.DirectoryInterface.GroupCollection(context, null), 
			"SP.Directory.MembershipResult" => new MembershipResult(context, null), 
			"SP.Directory.MembersInfo" => new MembersInfo(context, null), 
			"SP.Directory.MyGroupsResult" => new MyGroupsResult(context, null), 
			"SP.Directory.Property" => new Property(context, null), 
			"SP.Directory.PropertyDictionary" => new PropertyDictionary(context, null), 
			"SP.Directory.User" => new Microsoft.SharePoint.Client.DirectoryInterface.User(context, null), 
			"SP.Directory.UserCollection" => new Microsoft.SharePoint.Client.DirectoryInterface.UserCollection(context, null), 
			"SP.Directory.UserRequestSchema" => new UserRequestSchema(context, null), 
			"SP.Directory.LinkRequestSchema" => new LinkRequestSchema(), 
			_ => null, 
		};
	}
}
