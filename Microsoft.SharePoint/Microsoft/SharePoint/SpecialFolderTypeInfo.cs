using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint;

internal class SpecialFolderTypeInfo
{
	private Dictionary<SpecialFolderType, Tuple<string, string, string>> m_saveToOneDriveTypeDict = new Dictionary<SpecialFolderType, Tuple<string, string, string>> { 
	{
		SpecialFolderType.Attachment,
		new Tuple<string, string, string>("Attachments", "vti_AttachmentsFolderGuid", SPResource.GetString("RssAttachmentsField"))
	} };

	public string TypeName { get; set; }

	public string FolderGuidPropertyName { get; set; }

	public string FolderLocalizedName { get; set; }

	public SpecialFolderTypeInfo(SpecialFolderType type)
	{
		if (m_saveToOneDriveTypeDict.ContainsKey(type))
		{
			Tuple<string, string, string> tuple = m_saveToOneDriveTypeDict[type];
			TypeName = tuple.Item1;
			FolderGuidPropertyName = tuple.Item2;
			FolderLocalizedName = tuple.Item3;
		}
	}
}
