using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialPostReference", ServerTypeId = "5952A7BE-5EF5-4246-8760-48544F41EAB9", ValueObject = true)]
public class SPSocialPostReference
{
	[ClientCallableProperty(SetProperty = false)]
	public string ThreadId { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public int ThreadOwnerIndex { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialPost Post { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialThread Digest { get; internal set; }

	private SPSocialPostReference()
	{
		ThreadOwnerIndex = -1;
	}

	private SPSocialPostReference(SPMicrofeedThread mfThread, Microsoft.Office.Server.Social.SPSocialActorArrayBuilder actorArrayBuilder, bool createTargetDigest)
	{
		ThreadId = mfThread.RefRoot.ID;
		if (mfThread.RefRoot != null && mfThread.RefRoot.RootPostOwner != null)
		{
			ThreadOwnerIndex = actorArrayBuilder.GetOrAdd(mfThread.RefRoot.RootPostOwner);
		}
		if (createTargetDigest)
		{
			Digest = SPSocialThread.CreateReferenceTargetDigest(mfThread);
			return;
		}
		Post = SPSocialPost.Create(mfThread, mfThread.RefReply, actorArrayBuilder);
		if (Post == null)
		{
			Post = SPSocialPost.Create(mfThread, mfThread.RefRoot, actorArrayBuilder);
		}
	}

	internal static SPSocialPostReference Create(SPMicrofeedThread mfThread, Microsoft.Office.Server.Social.SPSocialActorArrayBuilder actorArrayBuilder, bool createTargetDigest)
	{
		if (!(mfThread.RefRoot == null))
		{
			return new SPSocialPostReference(mfThread, actorArrayBuilder, createTargetDigest);
		}
		return null;
	}

	internal static SPSocialPostReference FromClient(SocialPostReference reference)
	{
		if (reference != null)
		{
			SPSocialPostReference sPSocialPostReference = new SPSocialPostReference();
			sPSocialPostReference.ThreadId = reference.ThreadId;
			sPSocialPostReference.Post = SPSocialPost.FromClient(reference.Post);
			sPSocialPostReference.Digest = SPSocialThread.FromClient(reference.Digest);
			return sPSocialPostReference;
		}
		return null;
	}

	internal void ProcessCrossDomainImages()
	{
		if (Post != null)
		{
			Post.ProcessCrossDomainImages();
		}
		if (Digest != null)
		{
			Digest.ProcessCrossDomainImages();
		}
	}
}
