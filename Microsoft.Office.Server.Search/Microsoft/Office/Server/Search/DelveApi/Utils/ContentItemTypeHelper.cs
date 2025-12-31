using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;

namespace Microsoft.Office.Server.Search.DelveApi.Utils;

internal sealed class ContentItemTypeHelper
{
	public static Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType, List<string>> ItemTypeToFileExtensionsDictionary { get; private set; }

	public static Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType, List<string>> ItemTypeToContentClassesDictionary { get; private set; }

	public static Dictionary<string, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> FileExtensionToItemTypeDictionary { get; private set; }

	public static Dictionary<string, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> ContentClassToItemTypeDictionary { get; private set; }

	public static Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType[] GraphSupportedFileTypes { get; private set; }

	static ContentItemTypeHelper()
	{
		ItemTypeToFileExtensionsDictionary = new Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType, List<string>>
		{
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.PowerPoint,
				new List<string> { "ppt", "pptx", "pot", "ppa", "pps", "pptm", "odp" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Word,
				new List<string> { "doc", "docx", "docm", "dot", "dotx", "odt" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Excel,
				new List<string> { "xls", "xlsx", "xlb", "xlc", "xlsb", "xlsm", "xlt", "odc", "ods" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Pdf,
				new List<string> { "pdf" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.OneNote,
				new List<string> { "one", "onepkg" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.InfoPath,
				new List<string> { "xsf", "xsn" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Visio,
				new List<string>
				{
					"vsd", "vsdx", "vss", "vst", "vdx", "vtx", "vsx", "vstx", "vssm", "vdw",
					"vsdm", "vssx", "vstm", "vsw"
				}
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Publisher,
				new List<string> { "pub", "puz" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Project,
				new List<string> { "mpp", "mpt", "mpd" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Access,
				new List<string>
				{
					"accdb", "mdb", "laccdb", "snp", "accdr", "mde", "accde", "accdt", "adp", "mdt",
					"mdw", "mat", "accda", "mar", "accdc", "ade", "mda", "accdp", "maf", "mam",
					"accdu", "maq"
				}
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Mail,
				new List<string> { "eml", "msg" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Csv,
				new List<string> { "csv" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Archive,
				new List<string> { "zip", "tar", "rar", "tar.gz" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Xps,
				new List<string> { "xps" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Audio,
				new List<string> { "mp3", "flac", "aif", "m3u", "m4a", "wav", "wma", "ogg", "oga", "alac" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Video,
				new List<string> { "avi", "asf", "mp4", "mov", "mpg", "3g2", "3gp", "asx", "wmv", "mpeg" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Image,
				new List<string> { "tiff", "tif", "png", "bmp", "gif", "jpg", "jpeg" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Web,
				new List<string> { "aspx", "html", "htm" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Text,
				new List<string> { "txt", "rtf" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Xml,
				new List<string> { "xml" }
			}
		};
		ItemTypeToContentClassesDictionary = new Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType, List<string>>
		{
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.SPSite,
				new List<string> { "STS_Web" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.SPPage,
				new List<string> { "STS_ListItem_850", "STS_ListItem_WebPageLibrary" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.SPLink,
				new List<string> { "STS_ListItem_Links" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.SPTask,
				new List<string> { "STS_ListItem_Tasks", "STS_ListItem_TasksWithTimelineAndHierarchy", "STS_ListItem_GanttTasks" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.SPEvent,
				new List<string> { "STS_ListItem_Events" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.SPAnnouncement,
				new List<string> { "STS_ListItem_Announcements" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.SPContact,
				new List<string> { "STS_ListItem_Contacts" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.SPSurvey,
				new List<string> { "STS_ListItem_Survey" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.SPDiscussion,
				new List<string> { "STS_ListItem_DiscussionBoard" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.SPIssue,
				new List<string> { "STS_ListItem_IssueTracking" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.SPForm,
				new List<string> { "STS_ListItem_XMLForm" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.SPBlogPost,
				new List<string> { "STS_ListItem_Posts" }
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.SPComment,
				new List<string> { "STS_ListItem_Comments" }
			}
		};
		FileExtensionToItemTypeDictionary = new Dictionary<string, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType>();
		foreach (KeyValuePair<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType, List<string>> item in ItemTypeToFileExtensionsDictionary)
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType key = item.Key;
			List<string> value = item.Value;
			foreach (string item2 in value)
			{
				FileExtensionToItemTypeDictionary.Add(item2, key);
			}
		}
		ContentClassToItemTypeDictionary = new Dictionary<string, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType>();
		foreach (KeyValuePair<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType, List<string>> item3 in ItemTypeToContentClassesDictionary)
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType key2 = item3.Key;
			List<string> value2 = item3.Value;
			foreach (string item4 in value2)
			{
				ContentClassToItemTypeDictionary.Add(item4, key2);
			}
		}
		GraphSupportedFileTypes = new Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType[9]
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Excel,
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.OneNote,
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.PowerPoint,
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Word,
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.ExternalContent,
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Video,
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Story,
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Pdf,
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Visio
		};
	}

	public static IList<string> GetFileExtensionsForItemType(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType itemType)
	{
		if (ItemTypeToFileExtensionsDictionary.TryGetValue(itemType, out var value))
		{
			return value;
		}
		return new List<string>();
	}

	public static IList<string> GetContentClassesForItemType(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType itemType)
	{
		if (ItemTypeToContentClassesDictionary.TryGetValue(itemType, out var value))
		{
			return value;
		}
		return new List<string>();
	}

	public static IEnumerable<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> GetAllItemTypes()
	{
		return Enum.GetValues(typeof(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType)).Cast<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType>();
	}

	public static Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType GetTypeFromFileExtension(string value)
	{
		if (value == null)
		{
			return Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Other;
		}
		if (FileExtensionToItemTypeDictionary.TryGetValue(value, out var value2))
		{
			return value2;
		}
		return Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Other;
	}

	public static Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType GetTypeFromContentClass(string value)
	{
		if (value == null)
		{
			return Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Other;
		}
		if (ContentClassToItemTypeDictionary.TryGetValue(value, out var value2))
		{
			return value2;
		}
		return Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Other;
	}
}
