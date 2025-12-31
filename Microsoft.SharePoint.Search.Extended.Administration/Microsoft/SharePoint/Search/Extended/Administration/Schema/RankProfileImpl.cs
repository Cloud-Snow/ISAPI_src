using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class RankProfileImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, RankProfile
{
	private readonly long ID;

	private QualityComponentCollection qualityComponentCollection;

	private FullTextIndexRankCollection fullTextIndexRankCollection;

	private ManagedPropertyBoostCollection managedPropertyBoostCollection;

	private ManagedProperty freshnessManagedPropertyReference;

	public string Name { get; private set; }

	public bool isDefault { get; private set; }

	public string RankModelName { get; set; }

	public long StopWordThreshold { get; set; }

	public long PositionStopWordThreshold { get; set; }

	public int QualityWeight { get; set; }

	public int AuthorityWeight { get; set; }

	public int QueryAuthorityWeight { get; set; }

	public int FreshnessWeight { get; set; }

	public DateTimeResolutionType FreshnessResolution { get; set; }

	private string FreshnessManagedPropertyName { get; set; }

	public ManagedProperty FreshnessManagedPropertyReference
	{
		get
		{
			if (FreshnessManagedPropertyName != null && !"".Equals(FreshnessManagedPropertyName))
			{
				ManagedPropertyDTO dto = interceptor.Execute(() => base.Service.GetManagedProperty(FreshnessManagedPropertyName));
				freshnessManagedPropertyReference = new ManagedPropertyImpl(dto, serviceLocator);
			}
			return freshnessManagedPropertyReference;
		}
		set
		{
			if (value != null)
			{
				interceptor.ExecuteVoid(delegate
				{
					base.Service.SetFreshnessManagedPropertyReference(ID, value.Name);
				});
				FreshnessManagedPropertyName = value.Name;
			}
		}
	}

	public RankProfileImpl(RankProfileDTO dto, ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
		Name = dto.Name;
		isDefault = dto.isDefault;
		RankModelName = dto.RankModelName;
		StopWordThreshold = dto.StopWordThreshold;
		PositionStopWordThreshold = dto.PositionStopWordThreshold;
		QualityWeight = dto.QualityWeight;
		AuthorityWeight = dto.AuthorityWeight;
		QueryAuthorityWeight = dto.QueryAuthorityWeight;
		FreshnessWeight = dto.FreshnessWeight;
		FreshnessManagedPropertyName = dto.FreshnessManagedPropertyName;
		FreshnessResolution = (DateTimeResolutionType)dto.FreshnessResolution;
		ID = dto.ID;
	}

	public QualityComponentCollection GetQualityComponents()
	{
		if (qualityComponentCollection == null)
		{
			qualityComponentCollection = new QualityComponentCollectionImpl(ID, serviceLocator);
		}
		return qualityComponentCollection;
	}

	public QualityComponent CreateQualityComponent(ManagedProperty managedPropertyReference, int Weight)
	{
		QualityComponentDTO dto = interceptor.Execute(() => base.Service.CreateQualityComponent(ID, managedPropertyReference.Name, Weight));
		return new QualityComponentImpl(ID, dto, serviceLocator);
	}

	public void makeDefault()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.MakeDefaultRankProfile(ID);
		});
	}

	public FullTextIndexRankCollection GetFullTextIndexRanks()
	{
		if (fullTextIndexRankCollection == null)
		{
			fullTextIndexRankCollection = new FullTextIndexRankCollectionImpl(ID, serviceLocator);
		}
		return fullTextIndexRankCollection;
	}

	public FullTextIndexRankComponent CreateFullTextIndexRankComponent(FullTextIndex fullTextIndexReference)
	{
		FullTextIndexRankComponentDTO dto = interceptor.Execute(() => base.Service.CreateFullTextIndexRankComponent(ID, fullTextIndexReference.Name));
		return new FullTextIndexRankComponentImpl(ID, dto, serviceLocator);
	}

	public ManagedPropertyBoostCollection GetManagedPropertyBoosts()
	{
		if (managedPropertyBoostCollection == null)
		{
			managedPropertyBoostCollection = new ManagedPropertyBoostCollectionImpl(ID, serviceLocator);
		}
		return managedPropertyBoostCollection;
	}

	public ManagedPropertyBoostComponent CreateManagedPropertyBoostComponent(ManagedProperty managedPropertyReference, string BoostValue)
	{
		ManagedPropertyBoostComponentDTO dto = interceptor.Execute(() => base.Service.CreateManagedPropertyBoostComponent(ID, managedPropertyReference.Name, BoostValue));
		return new ManagedPropertyBoostComponentImpl(ID, dto, serviceLocator);
	}

	public void Delete()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.DeleteRankProfile(new RankProfileDTO(this)
			{
				ID = ID
			});
		});
	}

	public void Update()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.UpdateRankProfile(new RankProfileDTO(this)
			{
				ID = ID
			});
		});
	}

	public override bool Equals(object obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (obj.GetType() != typeof(RankProfileImpl))
		{
			return false;
		}
		return Equals((RankProfileImpl)obj);
	}

	public bool Equals(RankProfileImpl obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (obj.ID == ID && object.Equals(obj.Name, Name) && obj.isDefault.Equals(isDefault) && object.Equals(obj.RankModelName, RankModelName) && obj.StopWordThreshold == StopWordThreshold && obj.PositionStopWordThreshold == PositionStopWordThreshold && obj.QualityWeight == QualityWeight && obj.AuthorityWeight == AuthorityWeight && obj.QueryAuthorityWeight == QueryAuthorityWeight && obj.FreshnessWeight == FreshnessWeight && object.Equals(obj.FreshnessResolution, FreshnessResolution))
		{
			return object.Equals(obj.FreshnessManagedPropertyName, FreshnessManagedPropertyName);
		}
		return false;
	}

	public override int GetHashCode()
	{
		int hashCode = ID.GetHashCode();
		hashCode = (hashCode * 397) ^ ((Name != null) ? Name.GetHashCode() : 0);
		hashCode = (hashCode * 397) ^ isDefault.GetHashCode();
		hashCode = (hashCode * 397) ^ ((RankModelName != null) ? RankModelName.GetHashCode() : 0);
		hashCode = (hashCode * 397) ^ StopWordThreshold.GetHashCode();
		hashCode = (hashCode * 397) ^ PositionStopWordThreshold.GetHashCode();
		hashCode = (hashCode * 397) ^ QualityWeight;
		hashCode = (hashCode * 397) ^ AuthorityWeight;
		hashCode = (hashCode * 397) ^ QueryAuthorityWeight;
		hashCode = (hashCode * 397) ^ FreshnessWeight;
		hashCode = (hashCode * 397) ^ FreshnessResolution.GetHashCode();
		return (hashCode * 397) ^ ((FreshnessManagedPropertyName != null) ? FreshnessManagedPropertyName.GetHashCode() : 0);
	}
}
