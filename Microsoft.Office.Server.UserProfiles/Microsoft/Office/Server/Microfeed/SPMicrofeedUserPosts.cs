using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedUserPosts", ServerTypeId = "C3FD2C40-E620-4307-A653-C0C28FC197EB", ValueObject = true)]
[DataContract(Name = "MFUP", Namespace = "http://Microsoft/Office/Server/Microfeed")]
[Obsolete("This class is for internal use only", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMicrofeedUserPosts
{
	internal UserProfile Profile { get; set; }

	[ClientCallableProperty]
	[DataMember(Name = "a", EmitDefaultValue = false)]
	public SPMicrofeedPostOptionCollection PostOptions { get; set; }

	[ClientCallableProperty]
	[DataMember(Name = "b", EmitDefaultValue = false)]
	public string AccountName { get; set; }

	public SPMicrofeedUserPosts()
	{
		PostOptions = new SPMicrofeedPostOptionCollection();
		AccountName = string.Empty;
		Profile = null;
	}

	public SPMicrofeedUserPosts(string accountName, SPMicrofeedPostOptions postOptions)
		: this()
	{
		AccountName = accountName;
		PostOptions.Add(postOptions);
	}

	internal SPMicrofeedUserPosts(UserProfile userProfile, SPMicrofeedPostOptions postOptions)
		: this(userProfile.AccountName, postOptions)
	{
		Profile = userProfile;
	}

	internal SPMicrofeedUserPosts SerializeToClientResult()
	{
		AccountName = Microsoft.Office.Server.Microfeed.DcsString<SPMicrofeedUserPosts>.ToDcsString(this);
		return this;
	}

	internal static MicrofeedUserPosts ToClient(SPMicrofeedUserPosts srvrObj)
	{
		MicrofeedUserPosts microfeedUserPosts = new MicrofeedUserPosts();
		if (srvrObj != null)
		{
			microfeedUserPosts.AccountName = Microsoft.Office.Server.Microfeed.DcsString<SPMicrofeedUserPosts>.ToDcsString(srvrObj);
		}
		return microfeedUserPosts;
	}

	internal static SPMicrofeedUserPosts ToServer(MicrofeedUserPosts clientObj)
	{
		SPMicrofeedUserPosts result = null;
		if (clientObj != null)
		{
			result = Microsoft.Office.Server.Microfeed.DcsString<SPMicrofeedUserPosts>.FromDcsString(clientObj.AccountName);
		}
		return result;
	}
}
