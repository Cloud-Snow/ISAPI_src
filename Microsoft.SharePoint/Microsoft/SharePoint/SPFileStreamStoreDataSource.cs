using System;
using System.Linq;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal class SPFileStreamStoreDataSource : ISPFileStreamStoreDataSource
{
	private SPBasePermissions m_perms;

	private int? m_userId = null;

	private SPRbsCollectionId m_rbsId = SPRbsCollectionId.Invalid;

	private Guid m_dbId = Guid.Empty;

	private Guid m_siteId = Guid.Empty;

	private Guid m_docId = Guid.Empty;

	private Guid m_parentId = Guid.Empty;

	private int m_histVer = -1;

	private SPFileLevel m_lvl;

	private int? m_contVer = null;

	private bool m_fileExists;

	private long m_nextBSNContent = 1L;

	private long m_nextBSNContentAlloc = 1L;

	private long m_nextMetadataBSN = 1L;

	private SPFileStreamSchema m_sourceSchm = SPFileStreamSchema.Unknown;

	private SqlSession m_sess;

	private string m_servRelUrl;

	private long m_oldstreamLen;

	private byte[] m_acceptablePartitions;

	public long ContentAllocBsn => m_nextBSNContentAlloc;

	public long OldStreamLength => m_oldstreamLen;

	public string ServerRelativeUrl => m_servRelUrl;

	public SPBasePermissions EffectivePermMask => m_perms;

	public int? UserId => m_userId;

	public string UserName => null;

	public SPRbsCollectionId RbsCollectionId => m_rbsId;

	public Guid DatabaseId => m_dbId;

	public Guid SiteId => m_siteId;

	public Guid DocId => m_docId;

	public Guid ParentId => m_parentId;

	public int HistVersion => m_histVer;

	public SPFileLevel Level => m_lvl;

	public int? ContentVersion => m_contVer;

	public bool FileExists => m_fileExists;

	public SPFileStreamSchema StreamSchema => m_sourceSchm;

	public SqlSession SqlSession => m_sess;

	internal SPFileStreamStoreDataSource(Guid databaseId)
	{
		m_dbId = databaseId;
		m_acceptablePartitions = new byte[0];
	}

	internal SPFileStreamStoreDataSource(Guid databaseId, Guid siteId, Guid parentId, Guid docId, string servRelUrl, long oldStreamLen, int histVersion, SPFileLevel level, int? contentVersion, bool fileExists, long nextBSNContent, long nextBSNContentAlloc, long nextMetadataBSN, SPFileStreamSchema sourceSchema, SPRbsCollectionId rbsCollId, int? userId, SPBasePermissions perms, SqlSession session, byte[] acceptablePartitions)
	{
		if (acceptablePartitions == null)
		{
			throw new ArgumentNullException("acceptablePartitions");
		}
		m_dbId = databaseId;
		m_siteId = siteId;
		m_docId = docId;
		m_parentId = parentId;
		m_histVer = histVersion;
		m_lvl = level;
		m_contVer = contentVersion;
		m_fileExists = fileExists;
		m_nextBSNContent = nextBSNContent;
		m_nextBSNContentAlloc = nextBSNContentAlloc;
		m_nextMetadataBSN = nextMetadataBSN;
		m_sourceSchm = sourceSchema;
		m_rbsId = rbsCollId;
		m_userId = userId;
		m_perms = perms;
		m_sess = session;
		m_servRelUrl = servRelUrl;
		m_oldstreamLen = oldStreamLen;
		m_acceptablePartitions = acceptablePartitions;
	}

	public bool DoesSupportPartition(byte partition)
	{
		if (m_acceptablePartitions != null)
		{
			return m_acceptablePartitions.Contains(partition);
		}
		return false;
	}

	public SPFileStreamStore CreateFileStreamStoreForContentAlloc(bool initedFromNativeCode)
	{
		return new SPFileStreamStore(251, this, initedFromNativeCode);
	}

	public long GetCurrentStoreBSN(byte partition)
	{
		return partition switch
		{
			0 => m_nextBSNContent, 
			251 => m_nextBSNContentAlloc, 
			249 => m_nextMetadataBSN, 
			_ => throw new InvalidOperationException("Unsupported partition by SPFileStreamStoreDataSource"), 
		};
	}

	public void UpdateBSN(long newCurrentStoreBSN, byte partition)
	{
		if (!m_acceptablePartitions.Contains(partition))
		{
			throw new InvalidOperationException("Unsupported partition by SPFileStreamStoreDataSource");
		}
		switch (partition)
		{
		case 0:
			m_nextBSNContent = newCurrentStoreBSN;
			m_nextBSNContentAlloc = newCurrentStoreBSN;
			break;
		case 251:
			m_nextBSNContentAlloc = newCurrentStoreBSN;
			break;
		case 249:
			m_nextMetadataBSN = newCurrentStoreBSN;
			break;
		default:
			throw new InvalidOperationException("Unsupported partition by SPFileStreamStoreDataSource");
		}
	}
}
