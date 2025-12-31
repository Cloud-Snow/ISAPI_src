using System;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedLink", ServerTypeId = "C02EF750-4F26-45A6-A8B5-58F391C6C490", ValueObject = true)]
[DataContract(Name = "ML", Namespace = "http://Microsoft/Office/Server/Microfeed")]
[Obsolete("Please use SPSocialAttachment instead", false)]
public class SPMicrofeedLink
{
	[ClientCallableProperty(SetProperty = false)]
	public SPMicrofeedStatusCode Status { get; internal set; }

	[DataMember(Name = "T")]
	private int dcsType
	{
		get
		{
			return (int)LinkType;
		}
		set
		{
			LinkType = (SPMicrofeedLinkType)value;
		}
	}

	[ClientCallableProperty]
	public SPMicrofeedLinkType LinkType { get; set; }

	[DataMember(Name = "L")]
	private string Link
	{
		get
		{
			return MBUtilities.UriToString(Href);
		}
		set
		{
			Href = MBUtilities.StringToUri(value);
		}
	}

	[ClientCallableProperty]
	public Uri Href { get; set; }

	[DataMember(Name = "S", EmitDefaultValue = false)]
	internal string Preview
	{
		get
		{
			return MBUtilities.UriToString(PreviewPictureUrl);
		}
		set
		{
			PreviewPictureUrl = MBUtilities.StringToUri(value);
		}
	}

	[ClientCallableProperty]
	public Uri PreviewPictureUrl { get; set; }

	[DataMember(Name = "X", EmitDefaultValue = false)]
	internal string Content
	{
		get
		{
			return MBUtilities.UriToString(ContentUri);
		}
		set
		{
			ContentUri = MBUtilities.StringToUri(value);
		}
	}

	[ClientCallableProperty]
	public Uri ContentUri { get; set; }

	[ClientCallable]
	[DataMember(Name = "N", EmitDefaultValue = false)]
	public string Name { get; set; }

	[ClientCallable]
	[DataMember(Name = "D", EmitDefaultValue = false)]
	public string Description { get; set; }

	[ClientCallable]
	[DataMember(Name = "V", EmitDefaultValue = false)]
	public uint Length { get; set; }

	[ClientCallable]
	[DataMember(Name = "W", EmitDefaultValue = false)]
	public uint Width { get; set; }

	[ClientCallable]
	[DataMember(Name = "H", EmitDefaultValue = false)]
	public uint Height { get; set; }

	[ClientCallable]
	[DataMember(Name = "PW", EmitDefaultValue = false)]
	public uint PreviewWidth { get; set; }

	[ClientCallable]
	[DataMember(Name = "PH", EmitDefaultValue = false)]
	public uint PreviewHeight { get; set; }

	[ClientCallable]
	[DataMember(Name = "C", EmitDefaultValue = false)]
	public SPMicrofeedLinkAction ClickAction { get; set; }

	internal SPMicrofeedLink(SPMicrofeedLink copy)
		: this(copy.LinkType, copy.Name, copy.Href.ToString(), copy.Description, copy.PreviewPictureUrl.ToString(), copy.Length)
	{
	}

	internal SPMicrofeedLink(SPMicrofeedLinkType mediaType, SPFieldUrlValue spfURL)
	{
		Initialize(mediaType, spfURL.Description, spfURL.Url);
	}

	internal SPMicrofeedLink(SPMicrofeedLinkType mediaType, string mediaName, string mediaHref, string mediaDescription = null, string mediaSnippetURI = null, uint length = 0u)
	{
		Initialize(mediaType, mediaName, mediaHref, mediaDescription, mediaSnippetURI, length);
	}

	public SPMicrofeedLink()
	{
		LinkType = SPMicrofeedLinkType.None;
		Name = string.Empty;
		Description = string.Empty;
		Href = MBUtilities.StringToUri("http://empty");
		PreviewPictureUrl = MBUtilities.StringToUri("http://empty");
	}

	internal static MicrofeedLink ToClient(SPMicrofeedLink srvrObj)
	{
		MicrofeedLink microfeedLink = new MicrofeedLink();
		if (srvrObj != null)
		{
			microfeedLink.LinkType = (MicrofeedLinkType)srvrObj.LinkType;
			microfeedLink.Name = srvrObj.Name;
			microfeedLink.Description = srvrObj.Description;
			microfeedLink.Href = srvrObj.Link;
			microfeedLink.PreviewPictureUrl = srvrObj.Preview;
			microfeedLink.ContentUri = srvrObj.Content;
			microfeedLink.Length = srvrObj.Length;
			microfeedLink.Width = srvrObj.Width;
			microfeedLink.Height = srvrObj.Height;
			microfeedLink.PreviewWidth = srvrObj.PreviewWidth;
			microfeedLink.PreviewHeight = srvrObj.PreviewHeight;
			microfeedLink.ClickAction = SPMicrofeedLinkAction.ToClient(srvrObj.ClickAction);
		}
		return microfeedLink;
	}

	internal static SPMicrofeedLink ToServer(MicrofeedLink clientObj)
	{
		SPMicrofeedLink sPMicrofeedLink = new SPMicrofeedLink();
		if (clientObj != null)
		{
			sPMicrofeedLink.Status = (SPMicrofeedStatusCode)clientObj.Status;
			sPMicrofeedLink.LinkType = (SPMicrofeedLinkType)clientObj.LinkType;
			sPMicrofeedLink.Name = clientObj.Name;
			sPMicrofeedLink.Description = clientObj.Description;
			sPMicrofeedLink.Link = clientObj.Href;
			sPMicrofeedLink.Preview = clientObj.PreviewPictureUrl;
			sPMicrofeedLink.Content = clientObj.ContentUri;
			sPMicrofeedLink.Length = clientObj.Length;
			sPMicrofeedLink.Width = clientObj.Width;
			sPMicrofeedLink.Height = clientObj.Height;
			sPMicrofeedLink.PreviewWidth = clientObj.PreviewWidth;
			sPMicrofeedLink.PreviewHeight = clientObj.PreviewHeight;
			sPMicrofeedLink.ClickAction = SPMicrofeedLinkAction.ToServer(clientObj.ClickAction);
		}
		return sPMicrofeedLink;
	}

	internal static SPMicrofeedLink Clone(SPMicrofeedLink source)
	{
		if (source != null)
		{
			SPMicrofeedLink sPMicrofeedLink = new SPMicrofeedLink();
			sPMicrofeedLink.Status = source.Status;
			sPMicrofeedLink.LinkType = source.LinkType;
			sPMicrofeedLink.Name = source.Name;
			sPMicrofeedLink.Description = source.Description;
			sPMicrofeedLink.Href = source.Href;
			sPMicrofeedLink.PreviewPictureUrl = source.PreviewPictureUrl;
			sPMicrofeedLink.ContentUri = source.ContentUri;
			sPMicrofeedLink.Length = source.Length;
			sPMicrofeedLink.Width = source.Width;
			sPMicrofeedLink.Height = source.Height;
			sPMicrofeedLink.PreviewWidth = source.PreviewWidth;
			sPMicrofeedLink.PreviewHeight = source.PreviewHeight;
			sPMicrofeedLink.ClickAction = SPMicrofeedLinkAction.Clone(source.ClickAction);
			return sPMicrofeedLink;
		}
		return null;
	}

	internal void Initialize(SPMicrofeedLinkType mediaType, string mediaName, string mediaHref, string mediaDescription = null, string mediaSnippetURI = null, uint length = 0u)
	{
		LinkType = mediaType;
		if (string.IsNullOrWhiteSpace(mediaHref))
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.InvalidMediaLinkURI);
		}
		if (string.IsNullOrWhiteSpace(mediaName) || "0384F497-14C2-4F3F-A097-8BFB4EEDC627" == mediaName)
		{
			Name = "";
		}
		else
		{
			Name = mediaName;
		}
		Description = mediaDescription;
		if (ValidURI(mediaHref, SPMicrofeedStatusCode.InvalidMediaLinkURI))
		{
			Href = new Uri(mediaHref);
		}
		if (!string.IsNullOrWhiteSpace(mediaSnippetURI) && ValidURI(mediaSnippetURI, SPMicrofeedStatusCode.InvalidMediaLinkSnippetURI))
		{
			PreviewPictureUrl = MBUtilities.StringToUri(mediaSnippetURI);
		}
		Length = length;
	}

	private bool ValidURI(string uri, SPMicrofeedStatusCode exceptionStatus)
	{
		try
		{
			Uri uri2 = new Uri(uri);
			if (uri2.Scheme != "http" && uri2.Scheme != "https")
			{
				throw new MicrofeedException(exceptionStatus);
			}
			return true;
		}
		catch (Exception excp)
		{
			throw new MicrofeedException(exceptionStatus, excp);
		}
	}

	private bool UriMatchesSupportedType(Uri uri)
	{
		string extension = Path.GetExtension(uri.LocalPath);
		string[] source;
		switch (LinkType)
		{
		case SPMicrofeedLinkType.Audio:
			source = new string[2] { ".mp3", ".wav" };
			break;
		case SPMicrofeedLinkType.Image:
			source = new string[3] { ".png", ".jpg", ".gif" };
			break;
		case SPMicrofeedLinkType.Movie:
			source = new string[2] { ".mov", ".mpg" };
			break;
		case SPMicrofeedLinkType.Webpage:
			return true;
		default:
			return false;
		}
		return source.Contains(extension);
	}

	internal void ConvertToZone(SPUrlZone zone)
	{
		Href = MBUtilities.DeserializeUrlFromStorage(Href, zone);
		PreviewPictureUrl = MBUtilities.DeserializeUrlFromStorage(PreviewPictureUrl, zone);
	}
}
