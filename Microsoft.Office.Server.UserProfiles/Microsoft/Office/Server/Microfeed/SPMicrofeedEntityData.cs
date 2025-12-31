using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Microfeed;

[DataContract(Name = "MFE", Namespace = "http://Microsoft/Office/Server/Microfeed")]
internal sealed class SPMicrofeedEntityData : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataObject_value;

	[DataMember(Name = "a", EmitDefaultValue = false)]
	public string DisplayName { get; set; }

	[DataMember(Name = "b", EmitDefaultValue = false)]
	public string PictureURI { get; set; }

	[DataMember(Name = "c", EmitDefaultValue = false)]
	public string PersonalURI { get; set; }

	[DataMember(Name = "d", EmitDefaultValue = false)]
	public string EntityURI { get; set; }

	[DataMember(Name = "e", EmitDefaultValue = false)]
	public string Description { get; set; }

	[DataMember(Name = "f")]
	public int EntityType { get; set; }

	[DataMember(Name = "g", EmitDefaultValue = false)]
	public string Identifier { get; set; }

	[DataMember(Name = "h", EmitDefaultValue = false)]
	public string LibraryName { get; set; }

	[DataMember(Name = "i", EmitDefaultValue = false)]
	public string LibraryUri { get; set; }

	[DataMember(Name = "j")]
	public string SiteID { get; set; }

	[DataMember(Name = "k")]
	public string WebID { get; set; }

	[DataMember(Name = "l")]
	public string PartitionID { get; set; }

	[DataMember(Name = "m")]
	public string UniqueID { get; set; }

	[DataMember(Name = "n", EmitDefaultValue = false)]
	public string Sid { get; set; }

	public ExtensionDataObject ExtensionData
	{
		get
		{
			return extensionDataObject_value;
		}
		set
		{
			extensionDataObject_value = value;
		}
	}

	internal SPMicrofeedEntityData(MicroBlogEntity mfEntity)
	{
		if (null == mfEntity)
		{
			throw new ArgumentNullException("mfEntity");
		}
		DisplayName = mfEntity.DisplayName;
		Description = mfEntity.Description;
		EntityType = (int)mfEntity.EntityType;
		Identifier = mfEntity.Identifier;
		PictureURI = MBUtilities.UriToString(mfEntity.PictureURI);
		PersonalURI = MBUtilities.UriToString(mfEntity.PersonalURI);
		EntityURI = MBUtilities.UriToString(mfEntity.EntityURI);
		LibraryUri = MBUtilities.UriToString(mfEntity.LibraryUri);
		LibraryName = mfEntity.LibraryName;
		SiteID = mfEntity.SiteID.ToString("N");
		WebID = mfEntity.WebID.ToString("N");
		PartitionID = mfEntity.PartitionID.ToString("N");
		UniqueID = mfEntity.UniqueID.ToString("N");
		Sid = mfEntity.SID;
	}
}
