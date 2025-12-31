using System;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal class SPFileAsFileStreamStoreDataSource : ISPFileStreamStoreDataSource
{
	private SPFile m_file;

	public long ContentAllocBsn => GetCurrentStoreBSN(251);

	public long OldStreamLength => m_file.Length;

	public string ServerRelativeUrl => m_file.ServerRelativeUrl;

	public SPBasePermissions EffectivePermMask => m_file.EffectiveRawPermissions;

	public int? UserId => m_file.Web.CurrentUser.ID;

	public string UserName => m_file.Web.CurrentUser.Name;

	public SPRbsCollectionId RbsCollectionId => m_file.Web.RbsCollectionId;

	public Guid DatabaseId => m_file.Web.Site.ContentDatabase.Id;

	public Guid SiteId => m_file.Web.Site.ID;

	public Guid DocId => m_file.UniqueId;

	public Guid ParentId => m_file.ParentId;

	public int HistVersion => 0;

	public SPFileLevel Level => m_file.Level;

	public int? ContentVersion => m_file.ContentVersion;

	public bool FileExists => m_file.Exists;

	public SPFileStreamSchema StreamSchema => m_file.StreamSchema;

	public SqlSession SqlSession => m_file.Web.Site.SqlSession;

	internal SPFileAsFileStreamStoreDataSource(SPFile file)
	{
		if (file == null)
		{
			throw new ArgumentNullException("file");
		}
		m_file = file;
	}

	public bool DoesSupportPartition(byte partition)
	{
		return partition != 0;
	}

	public SPFileStreamStore CreateFileStreamStoreForContentAlloc(bool initedFromNativeCode)
	{
		return new SPFileStreamStore(251, new SPFileAsFileStreamStoreDataSource(m_file), initedFromNativeCode);
	}

	public long GetCurrentStoreBSN(byte partition)
	{
		return partition switch
		{
			0 => m_file.NextBSN, 
			251 => m_file.NextBSNAllocated, 
			_ => m_file.MetadataNextBSN, 
		};
	}

	public void UpdateBSN(long newCurrentStoreBSN, byte partition)
	{
		m_file.UpdateStaticProps(newCurrentStoreBSN, partition);
	}
}
