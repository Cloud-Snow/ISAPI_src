using System;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedLinkAction", ServerTypeId = "B48E3E5D-7B7E-43BF-AD10-49CD766BB6FF", ValueObject = true)]
[DataContract(Name = "MLA", Namespace = "http://Microsoft/Office/Server/Microfeed")]
[Obsolete("Please use SPSocialAttachmentAction instead", false)]
public class SPMicrofeedLinkAction
{
	[DataMember(Name = "K")]
	private int dcsKind
	{
		get
		{
			return (int)Kind;
		}
		set
		{
			Kind = (SPMicrofeedLinkActionKind)value;
		}
	}

	[ClientCallableProperty]
	public SPMicrofeedLinkActionKind Kind { get; set; }

	[DataMember(Name = "A")]
	private string Link
	{
		get
		{
			return MBUtilities.UriToString(ActionUri);
		}
		set
		{
			ActionUri = MBUtilities.StringToUri(value);
		}
	}

	[ClientCallableProperty]
	public Uri ActionUri { get; set; }

	[ClientCallable]
	[DataMember(Name = "W", EmitDefaultValue = false)]
	public uint Width { get; set; }

	[ClientCallable]
	[DataMember(Name = "H", EmitDefaultValue = false)]
	public uint Height { get; set; }

	internal SPMicrofeedLinkAction()
	{
	}

	internal SPMicrofeedLinkAction(SPMicrofeedLinkActionKind kind, string uri, uint width, uint height)
	{
		Kind = kind;
		Link = uri;
		Width = width;
		Height = height;
	}

	internal static MicrofeedLinkAction ToClient(SPMicrofeedLinkAction srvrObj)
	{
		if (srvrObj == null)
		{
			return null;
		}
		MicrofeedLinkAction microfeedLinkAction = new MicrofeedLinkAction();
		microfeedLinkAction.Kind = (MicrofeedLinkActionKind)srvrObj.Kind;
		microfeedLinkAction.ActionUri = srvrObj.Link;
		microfeedLinkAction.Width = srvrObj.Width;
		microfeedLinkAction.Height = srvrObj.Height;
		return microfeedLinkAction;
	}

	internal static SPMicrofeedLinkAction ToServer(MicrofeedLinkAction clientObj)
	{
		if (clientObj == null)
		{
			return null;
		}
		SPMicrofeedLinkAction sPMicrofeedLinkAction = new SPMicrofeedLinkAction();
		sPMicrofeedLinkAction.Kind = (SPMicrofeedLinkActionKind)clientObj.Kind;
		sPMicrofeedLinkAction.Link = clientObj.ActionUri;
		sPMicrofeedLinkAction.Width = clientObj.Width;
		sPMicrofeedLinkAction.Height = clientObj.Height;
		return sPMicrofeedLinkAction;
	}

	internal static SPMicrofeedLinkAction Clone(SPMicrofeedLinkAction source)
	{
		if (source != null)
		{
			SPMicrofeedLinkAction sPMicrofeedLinkAction = new SPMicrofeedLinkAction();
			sPMicrofeedLinkAction.Kind = source.Kind;
			sPMicrofeedLinkAction.ActionUri = source.ActionUri;
			sPMicrofeedLinkAction.Width = source.Width;
			sPMicrofeedLinkAction.Height = source.Height;
			return sPMicrofeedLinkAction;
		}
		return null;
	}
}
