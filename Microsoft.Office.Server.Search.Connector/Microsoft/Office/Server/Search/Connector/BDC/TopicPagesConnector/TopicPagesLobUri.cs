using System;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;
using Microsoft.Office.Server.Security;

namespace Microsoft.Office.Server.Search.Connector.BDC.TopicPagesConnector;

internal class TopicPagesLobUri : LobUri
{
	private const string MODELPATH = "Config\\SearchConnectors\\TopicPages\\Model.xml";

	internal static string PROTOCOLSCHEME = "topicpages";

	internal static string PROTOCOLSCHEMESECURE = "topicpagess";

	private IEntity entity;

	private Identity identity;

	private ILobSystem lobSystem;

	private ILobSystemInstance lobSystemInstance;

	private static IMetadataCatalog catalog;

	private static object syncRoot = new object();

	private Uri sourceUri;

	public override IEntity Entity => entity;

	public override Identity Identity => identity;

	public override ILobSystem LobSystem => lobSystem;

	public override ILobSystemInstance LobSystemInstance => lobSystemInstance;

	public override IMetadataCatalog Catalog
	{
		get
		{
			EnsureCatalog();
			return catalog;
		}
	}

	public override Guid PartitionId
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	public override Uri SourceUri
	{
		get
		{
			return sourceUri;
		}
		set
		{
			sourceUri = value;
		}
	}

	public TopicPagesLobUri()
		: base("topicpages")
	{
		lobSystem = Catalog.GetLobSystem("TaxonomyCrawler");
	}

	public override void Initialize(IConnectionContext context)
	{
		Uri path = context.Path;
		string identifierValue = context.Path.ToString();
		lobSystemInstance = lobSystem.GetLobSystemInstances()[0].Value;
		try
		{
			switch (ConnectorUrlMapper.ParseUrl(path.ToString()))
			{
			case ConnectorUrlMapper.EntityType.TaxonomyRootWeb:
				identity = new Identity(identifierValue);
				entity = Catalog.GetEntity("TopicPagesConnector", "TaxonomyRootWeb");
				break;
			case ConnectorUrlMapper.EntityType.TaxonomyWeb:
				identity = new Identity(identifierValue);
				entity = Catalog.GetEntity("TopicPagesConnector", "TaxonomyWeb");
				break;
			default:
				entity = Catalog.GetEntity("TopicPagesConnector", "TaxonomyTerm");
				identity = new Identity(identifierValue);
				break;
			}
		}
		catch (ArgumentException)
		{
			entity = Catalog.GetEntity("TopicPagesConnector", "TaxonomyRootWeb");
		}
	}

	private static void EnsureCatalog()
	{
		lock (syncRoot)
		{
			if (catalog == null)
			{
				SecurityContext.RunAsProcess(delegate
				{
					catalog = StructuredRepository.LoadCatalog("Config\\SearchConnectors\\TopicPages\\Model.xml");
				});
			}
		}
	}
}
