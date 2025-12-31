using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Publishing;

[DataContract(Name = "SiteImageRenditions")]
public sealed class ImageRenditionCollection : ICollection<ImageRendition>, IEnumerable<ImageRendition>, IEnumerable
{
	private const int NotExistingFileId = -1;

	private const string RenditionsXmlFileName = "PublishingImageRenditions.xml";

	private static readonly string RenditionsLocation = CommonUtilities.ConcatUrls("_catalogs/masterpage", "PublishingImageRenditions.xml");

	private Guid siteId;

	private Guid webId;

	private Guid listId;

	private int itemId;

	[DataMember(Name = "NextId")]
	private int nextId;

	[DataMember(Name = "Renditions")]
	private List<ImageRendition> renditions;

	public ImageRendition this[int index] => renditions[index];

	public int Count => renditions.Count;

	public bool IsReadOnly => false;

	private ImageRenditionCollection()
	{
		renditions = new List<ImageRendition>();
	}

	public void Add(ImageRendition rendition)
	{
		if (rendition == null)
		{
			throw new ArgumentNullException("rendition");
		}
		rendition.ValidateOrThrow();
		rendition.Id = checked(nextId++);
		renditions.Add(rendition);
	}

	public void Clear()
	{
		renditions.Clear();
	}

	public bool Contains(ImageRendition rendition)
	{
		return renditions.Contains(rendition);
	}

	public void CopyTo(ImageRendition[] array, int arrayIndex)
	{
		renditions.CopyTo(array, arrayIndex);
	}

	public bool Remove(ImageRendition rendition)
	{
		return renditions.Remove(rendition);
	}

	internal ImageRendition GetRenditionById(int id)
	{
		return renditions.FirstOrDefault((ImageRendition r) => r.Id == id);
	}

	internal ImageRendition GetRenditionByNameAndDimensions(string name, int width, int height)
	{
		return renditions.FirstOrDefault((ImageRendition r) => r.Name.Equals(name, StringComparison.Ordinal) && r.Width == width && r.Height == height);
	}

	internal static void SetRenditionsCsom(List<ImageRendition> renditions)
	{
		if (SPContext.Current == null || SPContext.Current.Site == null)
		{
			throw new NotSupportedException();
		}
		Guid iD = SPContext.Current.Site.ID;
		ImageRenditionCollection imageRenditionCollection = GetRenditions(iD);
		Dictionary<int, ImageRendition> dictionary = imageRenditionCollection.renditions.ToDictionary((ImageRendition r) => r.Id);
		imageRenditionCollection.renditions.Clear();
		foreach (ImageRendition rendition in renditions)
		{
			bool flag = false;
			if (rendition.Id <= 0 || !dictionary.TryGetValue(rendition.Id, out var value))
			{
				value = new ImageRendition();
				flag = true;
			}
			value.Width = rendition.Width;
			value.Height = rendition.Height;
			value.Name = rendition.Name;
			if (flag)
			{
				imageRenditionCollection.Add(value);
			}
			else
			{
				imageRenditionCollection.renditions.Add(value);
			}
		}
		imageRenditionCollection.Update();
	}

	public void Update()
	{
		foreach (ImageRendition rendition in renditions)
		{
			rendition.ValidateOrThrow();
			rendition.IncrementVersionIfChanged();
		}
		bool flag = false;
		SPContext current2 = SPContext.Current;
		SPSite sPSite;
		if (current2 != null && current2.Site != null && current2.Site.ID == siteId)
		{
			sPSite = current2.Site;
			flag = true;
		}
		else
		{
			sPSite = new SPSite(siteId);
		}
		try
		{
			SetRenditions(sPSite, this);
		}
		finally
		{
			if (!flag)
			{
				sPSite.Dispose();
			}
		}
	}

	internal bool ShouldInvalidate(SPChangeItem change)
	{
		Guid beforeListId = change.ListId;
		int num = change.Id;
		if (change.ChangeType == SPChangeType.MoveAway)
		{
			beforeListId = change.BeforeListId;
			num = change.BeforeId;
		}
		if (change.WebId == webId && beforeListId == listId)
		{
			switch (change.ChangeType)
			{
			case SPChangeType.Add:
				return itemId == -1;
			case SPChangeType.Update:
			case SPChangeType.Delete:
			case SPChangeType.Rename:
			case SPChangeType.MoveAway:
			case SPChangeType.MoveInto:
			case SPChangeType.Restore:
			case SPChangeType.SystemUpdate:
				if (itemId != num)
				{
					return itemId == -1;
				}
				return true;
			}
		}
		return false;
	}

	internal static ImageRenditionCollection GetRenditions(Guid siteId)
	{
		ImageRenditionCollection result = null;
		ULS.SendTraceTag(1341128u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "GetRenditions: Reading image renditions for site {0}", siteId);
		SPSecurity.RunWithElevatedPrivileges(checked(delegate
		{
			using SPSite sPSite = new SPSite(siteId);
			using SPWeb sPWeb = sPSite.RootWeb;
			try
			{
				SPFile file = sPWeb.GetFile(CommonUtilities.ConcatUrls(sPSite.ServerRelativeUrl, RenditionsLocation));
				if (file != null && file.Exists)
				{
					using Stream stream = file.OpenBinaryStream();
					DataContractSerializer dataContractSerializer = new DataContractSerializer(typeof(ImageRenditionCollection));
					result = dataContractSerializer.ReadObject(stream) as ImageRenditionCollection;
					result.siteId = siteId;
					result.webId = sPWeb.ID;
					result.listId = file.Item.ParentList.ID;
					result.itemId = file.Item.ID;
					for (int i = 0; i < result.Count; i++)
					{
						ImageRendition imageRendition = result[i];
						if (!imageRendition.IsValid)
						{
							result.Remove(imageRendition);
							i--;
						}
						else
						{
							imageRendition.SaveCurrentValuesAsStored();
						}
					}
				}
			}
			catch (FileNotFoundException)
			{
				result = null;
			}
			catch (DirectoryNotFoundException)
			{
				result = null;
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(1341129u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "GetRenditions: Exception when attempting to read image renditions XML {0} {1}", ex3.Message, ex3.StackTrace);
				throw;
			}
			if (result == null)
			{
				ULS.SendTraceTag(1341130u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "GetRenditions: Image rendition XML not found, returning the default renditions...");
				Guid iD = sPWeb.GetCatalog(SPListTemplateType.MasterPageCatalog).ID;
				result = new ImageRenditionCollection
				{
					nextId = 1,
					siteId = siteId,
					webId = sPWeb.ID,
					listId = iD,
					itemId = -1
				};
			}
		}));
		return result;
	}

	private static void SetRenditions(SPSite site, ImageRenditionCollection renditions)
	{
		try
		{
			ULS.SendTraceTag(1341131u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SetRenditions: Saving new image renditions XML for site {0}", site.ID);
			SPWeb rootWeb = site.RootWeb;
			SPFile sPFile = null;
			SPFolder sPFolder = null;
			try
			{
				sPFile = rootWeb.GetFile(CommonUtilities.ConcatUrls(site.ServerRelativeUrl, RenditionsLocation));
				sPFolder = sPFile.ParentFolder;
				sPFile.DocumentLibrary.CheckPermissions(SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.DeleteListItems | SPBasePermissions.ApproveItems);
				if (sPFile.Exists && sPFile.CheckOutType == SPFile.SPCheckOutType.None)
				{
					sPFile.CheckOut();
				}
			}
			catch (FileNotFoundException)
			{
				sPFolder = rootWeb.GetCatalog(SPListTemplateType.MasterPageCatalog).RootFolder;
			}
			DataContractSerializer dataContractSerializer = new DataContractSerializer(typeof(ImageRenditionCollection));
			using (MemoryStream memoryStream = new MemoryStream())
			{
				dataContractSerializer.WriteObject(memoryStream, renditions);
				sPFile = sPFolder.Files.Add("PublishingImageRenditions.xml", memoryStream, overwrite: true);
			}
			SetImageRenditionsItemContentType(rootWeb, sPFile);
			if (sPFile.Level == SPFileLevel.Checkout)
			{
				sPFile.CheckIn(string.Empty, SPCheckinType.MajorCheckIn);
			}
			if (sPFile.Level == SPFileLevel.Draft)
			{
				if (sPFile.DocumentLibrary.EnableModeration)
				{
					sPFile.Approve(string.Empty);
				}
				else
				{
					sPFile.Publish(string.Empty);
				}
			}
			foreach (ImageRendition rendition in renditions.renditions)
			{
				rendition.SaveCurrentValuesAsStored();
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1341132u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "SetRenditions: Exception when attempting to write image renditions XML {0} {1}", ex2.Message, ex2.StackTrace);
			throw;
		}
	}

	private static void SetImageRenditionsItemContentType(SPWeb rootWeb, SPFile xmlFile)
	{
		SPContentType sPContentType = rootWeb.AvailableContentTypes[SPBuiltInContentTypeId.Document];
		if (sPContentType != null)
		{
			xmlFile.Item[SPBuiltInFieldId.ContentType] = sPContentType.Name;
			xmlFile.Item.SystemUpdate();
			ULS.SendTraceTag(2160272u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "SetImageRenditionsItemContentType: Set renditions file to use document content type in the catalogs list at {0}", rootWeb.Url);
		}
	}

	public IEnumerator<ImageRendition> GetEnumerator()
	{
		return renditions.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return renditions.GetEnumerator();
	}
}
