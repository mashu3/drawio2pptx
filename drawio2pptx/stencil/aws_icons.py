"""
AWS Architecture Icons stencil support.

Primary asset: the draw.io key → icon spec map (``_AWS4_ICON_MAP``) — explicit
mappings from ``shape=mxgraph.aws4.*`` / ``resourceIcon`` pairs to CDN SVG
URLs or aws4.xml stencil names.

Resolution order for a shape:
1. Look up keys in ``_AWS4_ICON_MAP`` (see ``_drawio_lookup_keys``) — explicit
   ``_url_spec`` / ``_aws4_spec`` entries and CDN URLs.
2. If missing, try aws4.xml-only fallbacks (illustration_* not listed, then
   generic unmapped aws4 shapes — avoid depending on this for known icons).

Sources:
- MKAbuMattar/aws-icons (npm, CDN) — official AWS Architecture Icons.
- weibeld/aws-icons-svg — selected icons where CDN differs.
- draw.io ``aws4.xml`` — stencil paths when no static SVG is mapped.
"""
import re
import base64
import time
from typing import Optional, Dict, List, Set, cast

_AWS_SHAPE_PREFIX_RE = re.compile(r"^mxgraph\.aws\d*(?:\.|$)")


def is_aws_shape_type(shape_type: Optional[str]) -> bool:
    """Return True for draw.io AWS stencil prefixes: aws, aws2, aws3, aws4."""
    if not shape_type:
        return False
    return bool(_AWS_SHAPE_PREFIX_RE.match(shape_type.lower()))

# Fallback: MKAbuMattar/aws-icons via jsDelivr (official AWS icons, npm package)
# https://github.com/MKAbuMattar/aws-icons — architecture-service/ and resource/
# Pinned: file names change between releases, so check the map before raising this version.
_AWS_ICON_CDN_BASE = "https://cdn.jsdelivr.net/npm/aws-icons@3.3.0/icons"
_ARCH = _AWS_ICON_CDN_BASE + "/architecture-service"
_RES = _AWS_ICON_CDN_BASE + "/resource"
_GROUP = _AWS_ICON_CDN_BASE + "/architecture-group"
_CATEGORY = _AWS_ICON_CDN_BASE + "/category"
# Icons of retired or renamed services: last release that still contains each file.
_ARCH_V2_1 = "https://cdn.jsdelivr.net/npm/aws-icons@2.1.0/icons/architecture-service"
_ARCH_V3_2 = "https://cdn.jsdelivr.net/npm/aws-icons@3.2.0/icons/architecture-service"
_RES_V3_2 = "https://cdn.jsdelivr.net/npm/aws-icons@3.2.0/icons/resource"

# Fallback for specific icons: weibeld/aws-icons-svg (raw GitHub)
# Some icons (CloudWatch Event, SQS Queue) are more accurate in weibeld
_AWS_ICON_SVG_BASE = (
    "https://raw.githubusercontent.com/weibeld/aws-icons-svg/main/"
    "q1-2022/Resource-Icons_01312022"
)
# Architecture service icons (weibeld) — a few Compute services are absent from npm aws-icons
_AWS_ARCH_SERVICE_WEIBELD_48 = (
    "https://raw.githubusercontent.com/weibeld/aws-icons-svg/main/"
    "q1-2022/Architecture-Service-Icons_01312022/Arch_Compute/48"
)
# Pinned: draw.io removed the individual stencil XML files from its repository in 32.0.1,
# so 31.4.5 is the last release tag that still contains aws4.xml.
_AWS4_STENCIL_XML_URL = (
    "https://raw.githubusercontent.com/jgraph/drawio/v31.4.5/src/main/webapp/stencils/aws4.xml"
)

# Process-local: avoid repeated HTTP fetches and full-xml regex work per icon.
_AWS4_XML_TEXT_CACHE: Optional[str] = None
_AWS4_SHAPE_SPEC_CACHE: Dict[str, Optional[tuple[str, float, float]]] = {}
# After a failed fetch, wait before retrying so each icon does not repeat the request.
_AWS4_XML_RETRY_SECONDS = 60.0
_AWS4_XML_FAILED_AT: Optional[float] = None


def _get_aws4_xml_text() -> Optional[str]:
    """Load draw.io ``aws4.xml`` once per process; subsequent calls reuse memory."""
    global _AWS4_XML_TEXT_CACHE, _AWS4_XML_FAILED_AT
    if _AWS4_XML_TEXT_CACHE is not None:
        return _AWS4_XML_TEXT_CACHE
    if (
        _AWS4_XML_FAILED_AT is not None
        and time.monotonic() - _AWS4_XML_FAILED_AT < _AWS4_XML_RETRY_SECONDS
    ):
        return None
    from ..logger import get_logger
    from ..media.image_utils import load_image_bytes

    xml_bytes = load_image_bytes(file_path=_AWS4_STENCIL_XML_URL)
    if not xml_bytes:
        _AWS4_XML_FAILED_AT = time.monotonic()
        get_logger().logger.warning(
            "Could not download the draw.io AWS stencil file; "
            "some AWS icons will be drawn as plain shapes: %s",
            _AWS4_STENCIL_XML_URL,
        )
        return None
    _AWS4_XML_FAILED_AT = None
    _AWS4_XML_TEXT_CACHE = xml_bytes.decode("utf-8", errors="ignore")
    return _AWS4_XML_TEXT_CACHE


def _reset_aws4_stencil_cache() -> None:
    """Clear in-process aws4.xml text and parsed shape specs (see ``clear_image_cache``)."""
    global _AWS4_XML_TEXT_CACHE, _AWS4_XML_FAILED_AT
    _AWS4_XML_TEXT_CACHE = None
    _AWS4_XML_FAILED_AT = None
    _AWS4_SHAPE_SPEC_CACHE.clear()


def _url_spec(
    value: str,
    *,
    cover_scale: Optional[float] = None,
) -> tuple:
    if cover_scale is None:
        return ("url", value)
    try:
        scale = float(cover_scale)
    except Exception:
        return ("url", value)
    if scale <= 1.0:
        return ("url", value)
    return ("url", value, {"cover_scale": scale})


def _aws4_spec(
    shape_name: str,
    background_hex: str,
    foreground_hex: str,
    canvas_w: float,
    canvas_h: float,
    *,
    cover_scale: Optional[float] = None,
) -> tuple:
    spec = ("aws4xml", shape_name, background_hex, foreground_hex, canvas_w, canvas_h)
    if cover_scale is None:
        return spec
    try:
        scale = float(cover_scale)
    except Exception:
        return spec
    if scale <= 1.0:
        return spec
    return (*spec, {"cover_scale": scale})


def _group_icon_spec(
    ref: str,
    *,
    padding_ratio: float = 0.18,
    padding_color_mode: str = "stroke",
    cover_scale: Optional[float] = None,
    match_label: Optional[str] = None,
    match_fill: Optional[str] = None,
) -> Dict[str, object]:
    """Spec for an aws4 group overlay icon entry.

    match_label / match_fill are optional conditions for variant lists.
    Entries without either condition act as the unconditional default.
    """
    entry: Dict[str, object] = {
        "spec": _url_spec(ref),
        "padding_ratio": float(padding_ratio),
        "padding_color_mode": padding_color_mode,
    }
    if cover_scale is not None:
        entry["cover_scale"] = float(cover_scale)
    if match_label is not None:
        entry["match_label"] = match_label
    if match_fill is not None:
        entry["match_fill"] = match_fill
    return entry

# ---------------------------------------------------------------------------
# Icon map (primary asset): draw.io key → resolution spec
# ---------------------------------------------------------------------------
# Keys use draw.io internals:
#   - Direct: ( "mxgraph.aws4.<shape>", None )
#   - resourceIcon: ( "mxgraph.aws4.resourceicon", "mxgraph.aws4.<resIcon>" )
#
# Values from helpers:
#   - _url_spec(url)     → ("url", url[, {"cover_scale": f}])
#   - _aws4_spec(...)    → ("aws4xml", shape_name, bg, fg, w, h[, meta])
#
# Palette sections below mirror draw.io AWS libraries (for maintenance).
# Group/container overlays are separate: ``_AWS4_GROUP_ICONS``.
# ---------------------------------------------------------------------------
_AWS4_ICON_MAP: Dict[tuple[str, Optional[str]], tuple] = {
    # -------------------------------------------------------------------------
    # AWS / Core services / legacy aliases (cross-category bootstrap mappings)
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.cloudwatch", None): _url_spec(f"{_ARCH}/AmazonCloudWatch.svg"),
    ("mxgraph.aws4.amazon_cloudwatch", None): _url_spec(f"{_ARCH}/AmazonCloudWatch.svg"),
    ("mxgraph.aws4.sns", None): _url_spec(f"{_ARCH}/AmazonSimpleNotificationService.svg"),
    ("mxgraph.aws4.amazon_sns", None): _url_spec(f"{_ARCH}/AmazonSimpleNotificationService.svg"),
    ("mxgraph.aws4.dynamodb", None): _url_spec(f"{_ARCH}/AmazonDynamoDB.svg"),
    ("mxgraph.aws4.amazon_dynamodb", None): _url_spec(f"{_ARCH}/AmazonDynamoDB.svg"),
    ("mxgraph.aws4.queue", None): _url_spec(f"{_AWS_ICON_SVG_BASE}/Res_Application-Integration/Res_48_Light/Res_Amazon-Simple-Queue-Service_Queue_48_Light.svg"),
    ("mxgraph.aws4.event_time_based", None): _url_spec(f"{_AWS_ICON_SVG_BASE}/Res_Management-Governance/Res_48_Light/Res_Amazon-CloudWatch_Event-Time-Based_48_Light.svg"),
    ("mxgraph.aws4.event_event_based", None): _url_spec(f"{_AWS_ICON_SVG_BASE}/Res_Management-Governance/Res_48_Light/Res_Amazon-CloudWatch_Event-Event-Based_48_Light.svg"),
    ("mxgraph.aws4.bucket_with_objects", None): _url_spec(f"{_AWS_ICON_SVG_BASE}/Res_Storage/Res_48_Light/Res_Amazon-Simple-Storage-Service_Bucket-With-Objects_48_Light.svg"),
    ("mxgraph.aws4.topic", None): _url_spec(f"{_RES}/AmazonSimpleNotificationServiceTopic.svg"),
    ("mxgraph.aws4.template", None): _url_spec(f"{_RES}/AWSCloudFormationTemplate.svg"),
    ("mxgraph.aws4.role", None): _url_spec(f"{_RES}/AWSIdentityAccessManagementRole.svg"),
    ("mxgraph.aws4.config", None): _url_spec(f"{_ARCH}/AWSConfig.svg"),
    ("mxgraph.aws4.aws_config", None): _url_spec(f"{_ARCH}/AWSConfig.svg"),
    ("mxgraph.aws4.guardduty", None): _url_spec(f"{_ARCH}/AmazonGuardDuty.svg"),
    ("mxgraph.aws4.amazon_guardduty", None): _url_spec(f"{_ARCH}/AmazonGuardDuty.svg"),
    ("mxgraph.aws4.cloudtrail", None): _url_spec(f"{_ARCH}/AWSCloudTrail.svg"),
    ("mxgraph.aws4.aws_cloudtrail", None): _url_spec(f"{_ARCH}/AWSCloudTrail.svg"),
    ("mxgraph.aws4.email", None): _url_spec(f"{_AWS_ICON_SVG_BASE}/Res_Business-Applications/Res_48_Light/Res_Amazon-Simple-Email-Service_Email_48_Light.svg"),
    ("mxgraph.aws4.email_notification", None): _url_spec(f"{_AWS_ICON_SVG_BASE}/Res_Application-Integration/Res_48_Light/Res_Amazon-Simple-Notification-Service_Email-Notification_48_Light.svg"),
    ("mxgraph.aws4.rule_2", None): _url_spec(f"{_RES}/AmazonCloudWatchRule.svg"),
    ("mxgraph.aws4.rule", None): _url_spec(f"{_RES}/AWSIoTRule.svg"),
    # -------------------------------------------------------------------------
    # AWS / General Resources
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", 'mxgraph.aws4.marketplace'): _url_spec(f"{_ARCH}/AWSMarketplace.svg"),
    ("mxgraph.aws4.marketplace", None): _url_spec(f"{_ARCH}/AWSMarketplaceDark.svg"),
    ("mxgraph.aws4.resourceicon", 'mxgraph.aws4.all_products'): _aws4_spec("all products", "#232F3E", "#FFFFFF", 68.0, 68.0),
    ("mxgraph.aws4.all_products", None): _aws4_spec("all products", "#FFFFFF", "#232F3D", 68.0, 68.0),
    ("mxgraph.aws4.resourceicon", 'mxgraph.aws4.general'): _aws4_spec("general", "#232F3E", "#FFFFFF", 64.0, 64.0),
    ("mxgraph.aws4.general", None): _aws4_spec("general", "#FFFFFF", "#232F3D", 64.0, 64.0),
    ("mxgraph.aws4.alert", None): _url_spec(f"{_RES}/Alert.svg"),
    ("mxgraph.aws4.authenticated_user", None): _url_spec(f"{_RES}/AuthenticatedUser.svg"),
    ("mxgraph.aws4.management_console2", None): _url_spec(f"{_RES}/AWSManagementConsole.svg"),
    ("mxgraph.aws4.camera2", None): _url_spec(f"{_RES}/Camera.svg"),
    ("mxgraph.aws4.chat", None): _url_spec(f"{_RES}/Chat.svg"),
    ("mxgraph.aws4.client", None): _url_spec(f"{_RES}/Client.svg"),
    ("mxgraph.aws4.cold_storage", None): _url_spec(f"{_RES}/ColdStorage.svg"),
    ("mxgraph.aws4.credentials", None): _url_spec(f"{_RES}/Credentials.svg"),
    ("mxgraph.aws4.corporate_data_center", None): _url_spec(f"{_RES}/Officebuilding.svg"),
    ("mxgraph.aws4.data_stream", None): _url_spec(f"{_RES}/DataStream.svg"),
    ("mxgraph.aws4.data_table", None): _url_spec(f"{_RES}/DataTable.svg"),
    ("mxgraph.aws4.disk", None): _url_spec(f"{_RES}/Disk.svg"),
    ("mxgraph.aws4.document", None): _url_spec(f"{_RES}/Document.svg"),
    ("mxgraph.aws4.resourceicon", 'mxgraph.aws4.documents'): _aws4_spec("documents", "#232F3E", "#FFFFFF", 64.0, 64.0),
    ("mxgraph.aws4.documents", None): _aws4_spec("documents", "#FFFFFF", "#232F3D", 64.0, 64.0),
    ("mxgraph.aws4.resourceicon", 'mxgraph.aws4.documents2'): _aws4_spec("documents2", "#232F3E", "#FFFFFF", 64.0, 64.0),
    ("mxgraph.aws4.documents2", None): _aws4_spec("documents2", "#FFFFFF", "#232F3D", 64.0, 64.0),
    ("mxgraph.aws4.resourceicon", 'mxgraph.aws4.documents3'): _url_spec(f"{_RES}/Documents.svg"),
    ("mxgraph.aws4.documents3", None): _url_spec(f"{_RES}/Documents.svg"),
    ("mxgraph.aws4.email_2", None): _url_spec(f"{_RES}/Email.svg"),
    ("mxgraph.aws4.forums", None): _url_spec(f"{_RES}/Forums.svg"),
    ("mxgraph.aws4.gear", None): _url_spec(f"{_RES}/Gear.svg"),
    ("mxgraph.aws4.generic_application", None): _url_spec(f"{_RES}/GenericApplication.svg"),
    ("mxgraph.aws4.generic_database", None): _url_spec(f"{_RES}/Database.svg"),
    ("mxgraph.aws4.generic_firewall", None): _url_spec(f"{_RES}/Firewall.svg"),
    ("mxgraph.aws4.git_repository", None): _url_spec(f"{_RES}/GitRepository.svg"),
    ("mxgraph.aws4.globe", None): _url_spec(f"{_RES}/Globe.svg"),
    ("mxgraph.aws4.folder", None): _url_spec(f"{_RES}/Folder.svg"),
    ("mxgraph.aws4.folders", None): _url_spec(f"{_RES}/Folders.svg"),
    ("mxgraph.aws4.internet", None): _url_spec(f"{_RES}/Internet.svg"),
    ("mxgraph.aws4.internet_alt1", None): _url_spec(f"{_RES}/Internetalt1.svg"),
    ("mxgraph.aws4.resourceicon", 'mxgraph.aws4.internet_alt2'): _aws4_spec("internet alt2", "#232F3E", "#FFFFFF", 64.0, 64.0),
    ("mxgraph.aws4.internet_alt2", None): _aws4_spec("internet alt2", "#FFFFFF", "#232F3D", 64.0, 64.0),
    ("mxgraph.aws4.internet_alt22", None): _url_spec(f"{_RES}/Internetalt2.svg"),
    ("mxgraph.aws4.json_script", None): _url_spec(f"{_RES}/JSONScript.svg"),
    ("mxgraph.aws4.logs", None): _url_spec(f"{_RES}/Logs.svg"),
    ("mxgraph.aws4.magnifying_glass_2", None): _url_spec(f"{_RES}/MagnifyingGlass.svg"),
    ("mxgraph.aws4.metrics", None): _url_spec(f"{_RES}/Metrics.svg"),
    ("mxgraph.aws4.mobile_client", None): _url_spec(f"{_RES}/Mobileclient.svg"),
    ("mxgraph.aws4.multimedia", None): _url_spec(f"{_RES}/Multimedia.svg"),
    ("mxgraph.aws4.office_building", None): _url_spec(f"{_RES}/Officebuilding.svg"),
    ("mxgraph.aws4.programming_language", None): _url_spec(f"{_RES}/ProgrammingLanguage.svg"),
    ("mxgraph.aws4.question", None): _url_spec(f"{_RES}/Question.svg"),
    ("mxgraph.aws4.recover", None): _url_spec(f"{_RES}/Recover.svg"),
    ("mxgraph.aws4.saml_token", None): _url_spec(f"{_RES}/SAMLtoken.svg"),
    ("mxgraph.aws4.ssl_padlock", None): _url_spec(f"{_RES}/SSLpadlock.svg"),
    ("mxgraph.aws4.tape_storage", None): _url_spec(f"{_RES}/Tapestorage.svg"),
    ("mxgraph.aws4.traditional_server", None): _url_spec(f"{_RES}/Server.svg"),
    ("mxgraph.aws4.user", None): _url_spec(f"{_RES}/User.svg"),
    ("mxgraph.aws4.users", None): _url_spec(f"{_RES}/Users.svg"),
    ("mxgraph.aws4.servers", None): _url_spec(f"{_RES}/Servers.svg"),
    ("mxgraph.aws4.external_toolkit", None): _url_spec(f"{_RES}/Toolkit.svg"),
    ("mxgraph.aws4.external_sdk", None): _url_spec(f"{_RES}/SDK.svg"),
    ("mxgraph.aws4.shield2", None): _url_spec(f"{_RES}/Shield.svg"),
    ("mxgraph.aws4.source_code", None): _url_spec(f"{_RES}/SourceCode.svg"),
    # -------------------------------------------------------------------------
    # AWS / Illustration
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.illustration_users", None): _aws4_spec("illustration users", "none", "#879196", 100.0, 100.0),
    ("mxgraph.aws4.illustration_notification", None): _aws4_spec("illustration notification", "none", "#879196", 100.0, 100.0),
    ("mxgraph.aws4.illustration_devices", None): _aws4_spec("illustration devices", "none", "#879196", 100.0, 100.0),
    ("mxgraph.aws4.illustration_office_building", None): _aws4_spec("illustration office building", "none", "#879196", 100.0, 100.0),
    ("mxgraph.aws4.illustration_desktop", None): _aws4_spec("illustration desktop", "none", "#879196", 100.0, 100.0),
    # -------------------------------------------------------------------------
    # AWS / AR & VR
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", 'mxgraph.aws4.ar_vr'): _aws4_spec("ar vr", "#BC1356", "#FFFFFF", 70.0, 70.0),
    ("mxgraph.aws4.ar_vr", None): _aws4_spec("ar vr", "#FFFFFF", "#BC1356", 70.0, 70.0),
    ("mxgraph.aws4.resourceicon", 'mxgraph.aws4.sumerian'): _aws4_spec("sumerian", "#BC1356", "#FFFFFF", 64.0, 64.0),
    ("mxgraph.aws4.sumerian", None): _aws4_spec("sumerian", "#FFFFFF", "#BC1356", 64.0, 64.0),
    # -------------------------------------------------------------------------
    # AWS / Application Integration
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.api_gateway", None): _url_spec(f"{_ARCH}/AmazonAPIGateway.svg"),
    ("mxgraph.aws4.application_integration", None): _url_spec(f"{_CATEGORY}/ApplicationIntegration.svg", cover_scale=1.3),
    ("mxgraph.aws4.amazon_api_gateway", None): _url_spec(f"{_ARCH}/AmazonAPIGateway.svg"),
    ("mxgraph.aws4.mq", None): _url_spec(f"{_ARCH}/AmazonMQ.svg"),
    ("mxgraph.aws4.amazon_mq", None): _url_spec(f"{_ARCH}/AmazonMQ.svg"),
    ("mxgraph.aws4.sqs", None): _url_spec(f"{_ARCH}/AmazonSimpleQueueService.svg"),
    ("mxgraph.aws4.amazon_sqs", None): _url_spec(f"{_ARCH}/AmazonSimpleQueueService.svg"),
    ("mxgraph.aws4.appsync", None): _url_spec(f"{_ARCH}/AWSAppSync.svg"),
    ("mxgraph.aws4.amazon_appsync", None): _url_spec(f"{_ARCH}/AWSAppSync.svg"),
    ("mxgraph.aws4.b2b_data_interchange", None): _url_spec(f"{_ARCH}/AWSB2BDataInterchange.svg"),
    ("mxgraph.aws4.amazon_b2b_data_interchange", None): _url_spec(f"{_ARCH}/AWSB2BDataInterchange.svg"),
    ("mxgraph.aws4.eventbridge", None): _url_spec(f"{_ARCH}/AmazonEventBridge.svg"),
    ("mxgraph.aws4.amazon_eventbridge", None): _url_spec(f"{_ARCH}/AmazonEventBridge.svg"),
    ("mxgraph.aws4.managed_workflows_for_apache_airflow", None): _url_spec(f"{_ARCH}/AmazonManagedWorkflowsforApacheAirflow.svg"),
    ("mxgraph.aws4.amazon_managed_workflows_for_apache_airflow", None): _url_spec(f"{_ARCH}/AmazonManagedWorkflowsforApacheAirflow.svg"),
    ("mxgraph.aws4.step_functions", None): _url_spec(f"{_ARCH}/AWSStepFunctions.svg"),
    ("mxgraph.aws4.amazon_step_functions", None): _url_spec(f"{_ARCH}/AWSStepFunctions.svg"),
    ("mxgraph.aws4.mobile_application", None): _url_spec(f"{_ARCH}/AWSConsoleMobileApplication.svg"),
    ("mxgraph.aws4.amazon_mobile_application", None): _url_spec(f"{_ARCH}/AWSConsoleMobileApplication.svg"),
    ("mxgraph.aws4.express_workflow", None): _url_spec(f"{_ARCH}/AWSExpressWorkflows.svg"),
    ("mxgraph.aws4.amazon_express_workflow", None): _url_spec(f"{_ARCH}/AWSExpressWorkflows.svg"),
    ("mxgraph.aws4.appflow", None): _url_spec(f"{_ARCH}/AmazonAppFlow.svg"),
    ("mxgraph.aws4.amazon_appflow", None): _url_spec(f"{_ARCH}/AmazonAppFlow.svg"),
    ("mxgraph.aws4.endpoint", None): _url_spec(f"{_RES}/AmazonAPIGatewayEndpoint.svg"),
    ("mxgraph.aws4.event", None): _url_spec(f"{_RES}/AmazonEventBridgeEvent.svg"),
    ("mxgraph.aws4.eventbridge_pipes", None): _url_spec(f"{_RES}/AmazonEventBridgePipes.svg"),
    ("mxgraph.aws4.eventbridge_custom_event_bus_resource", None): _url_spec(f"{_RES}/AmazonEventBridgeCustomEventBus.svg"),
    ("mxgraph.aws4.eventbridge_default_event_bus_resource", None): _url_spec(f"{_RES}/AmazonEventBridgeDefaultEventBus.svg"),
    ("mxgraph.aws4.eventbridge_saas_partner_event_bus_resource", None): _url_spec(f"{_RES}/AmazonEventBridgeSaasPartnerEvent.svg"),
    ("mxgraph.aws4.eventbridge_scheduler", None): _url_spec(f"{_RES}/AmazonEventBridgeScheduler.svg"),
    ("mxgraph.aws4.eventbridge_schema", None): _url_spec(f"{_RES}/AmazonEventBridgeSchema.svg"),
    ("mxgraph.aws4.eventbridge_schema_registry", None): _url_spec(f"{_RES}/AmazonEventBridgeSchemaRegistry.svg"),
    ("mxgraph.aws4.mq_broker", None): _url_spec(f"{_RES}/AmazonMQBroker.svg"),
    ("mxgraph.aws4.event_resource", None): _url_spec(f"{_RES}/AmazonEventBridgeEvent.svg"),
    ("mxgraph.aws4.http_notification", None): _url_spec(f"{_RES}/AmazonSimpleNotificationServiceHTTPNotification.svg"),
    ("mxgraph.aws4.message", None): _url_spec(f"{_RES}/AmazonSimpleQueueServiceMessage.svg"),
    ("mxgraph.aws4.rule_3", None): _url_spec(f"{_RES}/AmazonEventBridgeRule.svg"),
    # -------------------------------------------------------------------------
    # AWS / Analytics
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.analytics", None): _url_spec(f"{_CATEGORY}/Analytics.svg", cover_scale=1.3),
    ("mxgraph.aws4.athena", None): _url_spec(f"{_ARCH}/AmazonAthena.svg"),
    ("mxgraph.aws4.amazon_athena", None): _url_spec(f"{_ARCH}/AmazonAthena.svg"),
    ("mxgraph.aws4.datazone", None): _url_spec(f"{_ARCH}/AmazonDataZone.svg"),
    ("mxgraph.aws4.amazon_datazone", None): _url_spec(f"{_ARCH}/AmazonDataZone.svg"),
    ("mxgraph.aws4.cloudsearch2", None): _url_spec(f"{_ARCH}/AmazonCloudSearch.svg"),
    ("mxgraph.aws4.amazon_cloudsearch", None): _url_spec(f"{_ARCH}/AmazonCloudSearch.svg"),
    ("mxgraph.aws4.elasticsearch_service", None): _url_spec(f"{_ARCH}/AmazonOpenSearchService.svg"),
    ("mxgraph.aws4.amazon_elasticsearch_service", None): _url_spec(f"{_ARCH}/AmazonOpenSearchService.svg"),
    ("mxgraph.aws4.opensearch_service", None): _url_spec(f"{_ARCH}/AmazonOpenSearchService.svg"),
    ("mxgraph.aws4.emr", None): _url_spec(f"{_ARCH}/AmazonEMR.svg"),
    ("mxgraph.aws4.amazon_emr", None): _url_spec(f"{_ARCH}/AmazonEMR.svg"),
    ("mxgraph.aws4.finspace", None): _url_spec(f"{_ARCH}/AmazonFinSpace.svg"),
    ("mxgraph.aws4.amazon_finspace", None): _url_spec(f"{_ARCH}/AmazonFinSpace.svg"),
    ("mxgraph.aws4.kinesis", None): _url_spec(f"{_ARCH}/AmazonKinesis.svg"),
    ("mxgraph.aws4.amazon_kinesis", None): _url_spec(f"{_ARCH}/AmazonKinesis.svg"),
    ("mxgraph.aws4.kinesis_data_analytics", None): _url_spec(f"{_ARCH}/AmazonManagedServiceforApacheFlink.svg"),
    ("mxgraph.aws4.amazon_kinesis_data_analytics", None): _url_spec(f"{_ARCH}/AmazonManagedServiceforApacheFlink.svg"),
    ("mxgraph.aws4.kinesis_data_firehose", None): _url_spec(f"{_ARCH}/AmazonDataFirehose.svg"),
    ("mxgraph.aws4.amazon_kinesis_data_firehose", None): _url_spec(f"{_ARCH}/AmazonDataFirehose.svg"),
    ("mxgraph.aws4.kinesis_data_streams", None): _url_spec(f"{_ARCH}/AmazonKinesisDataStreams.svg"),
    ("mxgraph.aws4.amazon_kinesis_data_streams", None): _url_spec(f"{_ARCH}/AmazonKinesisDataStreams.svg"),
    ("mxgraph.aws4.kinesis_video_streams", None): _url_spec(f"{_ARCH}/AmazonKinesisVideoStreams.svg"),
    ("mxgraph.aws4.amazon_kinesis_video_streams", None): _url_spec(f"{_ARCH}/AmazonKinesisVideoStreams.svg"),
    ("mxgraph.aws4.managed_service_for_apache_flink", None): _url_spec(f"{_ARCH}/AmazonManagedServiceforApacheFlink.svg"),
    ("mxgraph.aws4.amazon_managed_service_for_apache_flink", None): _url_spec(f"{_ARCH}/AmazonManagedServiceforApacheFlink.svg"),
    ("mxgraph.aws4.quicksight", None): _url_spec(f"{_ARCH_V3_2}/AmazonQuickSight.svg"),
    ("mxgraph.aws4.amazon_quicksight", None): _url_spec(f"{_ARCH_V3_2}/AmazonQuickSight.svg"),
    ("mxgraph.aws4.clean_rooms", None): _url_spec(f"{_ARCH}/AWSCleanRooms.svg"),
    ("mxgraph.aws4.amazon_clean_rooms", None): _url_spec(f"{_ARCH}/AWSCleanRooms.svg"),
    ("mxgraph.aws4.redshift", None): _url_spec(f"{_ARCH}/AmazonRedshift.svg"),
    ("mxgraph.aws4.amazon_redshift", None): _url_spec(f"{_ARCH}/AmazonRedshift.svg"),
    ("mxgraph.aws4.data_pipeline", None): _url_spec(f"{_ARCH_V2_1}/AWSDataPipeline.svg"),
    ("mxgraph.aws4.aws_data_pipeline", None): _url_spec(f"{_ARCH_V2_1}/AWSDataPipeline.svg"),
    ("mxgraph.aws4.entity_resolution", None): _url_spec(f"{_ARCH}/AWSEntityResolution.svg"),
    ("mxgraph.aws4.aws_entity_resolution", None): _url_spec(f"{_ARCH}/AWSEntityResolution.svg"),
    ("mxgraph.aws4.managed_streaming_for_kafka", None): _url_spec(f"{_ARCH}/AmazonManagedStreamingforApacheKafka.svg"),
    ("mxgraph.aws4.amazon_managed_streaming_for_kafka", None): _url_spec(f"{_ARCH}/AmazonManagedStreamingforApacheKafka.svg"),
    ("mxgraph.aws4.glue", None): _url_spec(f"{_ARCH}/AWSGlue.svg"),
    ("mxgraph.aws4.aws_glue", None): _url_spec(f"{_ARCH}/AWSGlue.svg"),
    ("mxgraph.aws4.resourceicon", 'mxgraph.aws4.glue_databrew'): _url_spec(f"{_ARCH}/AWSGlueDataBrew.svg"),
    ("mxgraph.aws4.glue_databrew", None): _aws4_spec("glue databrew", "#FFFFFF", "#8C4FFF", 56.0, 56.0),
    ("mxgraph.aws4.aws_glue_databrew", None): _aws4_spec("glue databrew", "#FFFFFF", "#8C4FFF", 56.0, 56.0),
    ("mxgraph.aws4.glue_elastic_views", None): _url_spec(f"{_ARCH_V2_1}/AWSGlueElasticViews.svg"),
    ("mxgraph.aws4.aws_glue_elastic_views", None): _url_spec(f"{_ARCH_V2_1}/AWSGlueElasticViews.svg"),
    ("mxgraph.aws4.lake_formation", None): _url_spec(f"{_ARCH}/AWSLakeFormation.svg"),
    ("mxgraph.aws4.aws_lake_formation", None): _url_spec(f"{_ARCH}/AWSLakeFormation.svg"),
    ("mxgraph.aws4.data_exchange", None): _url_spec(f"{_ARCH}/AWSDataExchange.svg"),
    ("mxgraph.aws4.aws_data_exchange", None): _url_spec(f"{_ARCH}/AWSDataExchange.svg"),
    ("mxgraph.aws4.resourceicon", 'mxgraph.aws4.sql_workbench'): _aws4_spec("sql workbench", "#8C4FFF", "#FFFFFF", 74.0, 74.0),
    ("mxgraph.aws4.sql_workbench", None): _url_spec(f"{_RES}/AmazonRedshiftQueryEditorv20.svg"),
    ("mxgraph.aws4.amazon_redshift_query_editor", None): _url_spec(f"{_RES}/AmazonRedshiftQueryEditorv20.svg"),
    ("mxgraph.aws4.athena_data_source_connectors", None): _url_spec(f"{_RES}/AmazonAthenaDataSourceConnectors.svg"),
    ("mxgraph.aws4.search_documents", None): _url_spec(f"{_RES}/AmazonCloudSearchSearchDocuments.svg"),
    ("mxgraph.aws4.datazone_business_data_catalog", None): _url_spec(f"{_RES}/AmazonDataZoneBusinessDataCatalog.svg"),
    ("mxgraph.aws4.datazone_data_portal", None): _url_spec(f"{_RES}/AmazonDataZoneDataPortal.svg"),
    ("mxgraph.aws4.datazone_data_projects", None): _url_spec(f"{_RES}/AmazonDataZoneDataProjects.svg"),
    ("mxgraph.aws4.cluster", None): _url_spec(f"{_RES}/AmazonEMRHDFSCluster.svg"),
    ("mxgraph.aws4.msk_amazon_msk_connect", None): _url_spec(f"{_RES}/AmazonMSKAmazonMSKConnect.svg"),
    ("mxgraph.aws4.opensearch_service_cluster_administrator_node", None): _url_spec(f"{_RES}/AmazonOpenSearchServiceClusterAdministratorNode.svg"),
    ("mxgraph.aws4.opensearch_service_data_node", None): _url_spec(f"{_RES}/AmazonOpenSearchServiceDataNode.svg"),
    ("mxgraph.aws4.opensearch_service_index", None): _url_spec(f"{_RES}/AmazonOpenSearchServiceIndex.svg"),
    ("mxgraph.aws4.opensearch_observability", None): _url_spec(f"{_RES}/AmazonOpenSearchServiceObservability.svg"),
    ("mxgraph.aws4.opensearch_dashboards", None): _url_spec(f"{_RES}/AmazonOpenSearchServiceOpenSearchDashboards.svg"),
    ("mxgraph.aws4.opensearch_ingestion", None): _url_spec(f"{_RES}/AmazonOpenSearchServiceOpenSearchIngestion.svg"),
    ("mxgraph.aws4.opensearch_service_traces", None): _url_spec(f"{_RES}/AmazonOpenSearchServiceTraces.svg"),
    ("mxgraph.aws4.opensearch_service_ultrawarm_node", None): _url_spec(f"{_RES}/AmazonOpenSearchServiceUltraWarmNode.svg"),
    ("mxgraph.aws4.quicksight_paginated_reports", None): _url_spec(f"{_RES_V3_2}/AmazonQuicksightPaginatedReports.svg"),
    ("mxgraph.aws4.redshift_auto_copy", None): _url_spec(f"{_RES}/AmazonRedshiftAutocopy.svg"),
    ("mxgraph.aws4.redshift_data_sharing_governance", None): _url_spec(f"{_RES}/AmazonRedshiftDataSharingGovernance.svg"),
    ("mxgraph.aws4.data_lake_resource_icon", None): _url_spec(f"{_RES}/AWSLakeFormationDataLake.svg"),
    ("mxgraph.aws4.emr_engine", None): _url_spec(f"{_RES}/AmazonEMREMREngine.svg"),
    ("mxgraph.aws4.emr_engine_mapr_m3", None): _aws4_spec("emr engine mapr m3", "none", "#8C4FFF", 78.109, 59.258),
    ("mxgraph.aws4.emr_engine_mapr_m5", None): _aws4_spec("emr engine mapr m5", "none", "#8C4FFF", 78.109, 59.258),
    ("mxgraph.aws4.emr_engine_mapr_m7", None): _aws4_spec("emr engine mapr m7", "none", "#8C4FFF", 78.109, 59.258),
    ("mxgraph.aws4.hdfs_cluster", None): _url_spec(f"{_RES}/AmazonEMRCluster.svg"),
    ("mxgraph.aws4.dense_compute_node", None): _url_spec(f"{_RES}/AmazonRedshiftDenseComputeNode.svg"),
    ("mxgraph.aws4.dense_storage_node", None): _url_spec(f"{_RES}/AmazonRedshiftDenseStorageNode.svg"),
    ("mxgraph.aws4.redshift_ra3", None): _url_spec(f"{_RES}/AmazonRedshiftRA3.svg"),
    ("mxgraph.aws4.redshift_streaming_ingestion", None): _url_spec(f"{_RES}/AmazonRedshiftStreamingIngestion.svg"),
    ("mxgraph.aws4.data_exchange_for_apis", None): _url_spec(f"{_RES}/AWSDataExchangeforAPIs.svg"),
    ("mxgraph.aws4.aws_glue_for_ray", None): _url_spec(f"{_RES}/AWSGlueAWSGlueforRay.svg"),
    ("mxgraph.aws4.glue_crawlers", None): _url_spec(f"{_RES}/AWSGlueCrawler.svg"),
    ("mxgraph.aws4.glue_data_catalog", None): _url_spec(f"{_RES}/AWSGlueDataCatalog.svg"),
    ("mxgraph.aws4.aws_glue_data_quality", None): _url_spec(f"{_RES}/AWSGlueDataQuality.svg"),
    ("mxgraph.aws4.redshift_ml", None): _url_spec(f"{_RES}/AmazonRedshiftML.svg"),
    ("mxgraph.aws4.redshift_query_editor_v20_light", None): _url_spec(f"{_RES}/AmazonRedshiftQueryEditorv20.svg"),
    # -------------------------------------------------------------------------
    # AWS / Artificial Intelligence
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.augmented_ai", None): _url_spec(f"{_ARCH}/AmazonAugmentedAIA2I.svg", cover_scale=1.1),
    ("mxgraph.aws4.apache_mxnet_on_aws", None): _url_spec(f"{_ARCH}/ApacheMXNetonAWS.svg"),
    ("mxgraph.aws4.app_studio", None): _url_spec(f"{_ARCH}/AWSAppStudio.svg"),
    ("mxgraph.aws4.bedrock", None): _url_spec(f"{_ARCH}/AmazonBedrock.svg", cover_scale=1.1),
    ("mxgraph.aws4.codeguru_2", None): _url_spec(f"{_ARCH}/AmazonCodeGuru.svg"),
    ("mxgraph.aws4.codewhisperer", None): _url_spec(f"{_ARCH}/AmazonCodeWhisperer.svg"),
    ("mxgraph.aws4.comprehend", None): _url_spec(f"{_ARCH}/AmazonComprehend.svg"),
    ("mxgraph.aws4.comprehend_medical", None): _url_spec(f"{_ARCH}/AmazonComprehendMedical.svg"),
    ("mxgraph.aws4.deep_learning_amis", None): _url_spec(f"{_ARCH}/AWSDeepLearningAMIs.svg"),
    ("mxgraph.aws4.deep_learning_containers", None): _url_spec(f"{_ARCH}/AWSDeepLearningContainers.svg"),
    ("mxgraph.aws4.deepcomposer", None): _url_spec(f"{_ARCH_V3_2}/AWSDeepComposer.svg"),
    ("mxgraph.aws4.deeplens", None): _aws4_spec("deeplens", "#01A88D", "#FFFFFF", 70.0, 70.0),
    ("mxgraph.aws4.deepracer", None): _url_spec(f"{_ARCH}/AWSDeepRacer.svg"),
    ("mxgraph.aws4.devops_guru", None): _url_spec(f"{_ARCH}/AmazonDevOpsGuru.svg"),
    ("mxgraph.aws4.elastic_inference_2", None): _url_spec(f"{_ARCH}/AmazonElasticInference.svg"),
    ("mxgraph.aws4.forecast", None): _url_spec(f"{_ARCH}/AmazonForecast.svg"),
    ("mxgraph.aws4.fraud_detector", None): _url_spec(f"{_ARCH}/AmazonFraudDetector.svg"),
    ("mxgraph.aws4.healthimaging", None): _url_spec(f"{_ARCH}/AWSHealthImaging.svg"),
    ("mxgraph.aws4.healthlake", None): _url_spec(f"{_ARCH}/AWSHealthLake.svg"),
    ("mxgraph.aws4.healthscribe", None): _url_spec(f"{_ARCH}/AWSHealthScribe.svg"),
    ("mxgraph.aws4.kendra", None): _url_spec(f"{_ARCH}/AmazonKendra.svg"),
    ("mxgraph.aws4.lex", None): _url_spec(f"{_ARCH}/AmazonLex.svg"),
    ("mxgraph.aws4.lookout_for_equipment", None): _url_spec(f"{_ARCH}/AmazonLookoutforEquipment.svg"),
    ("mxgraph.aws4.lookout_for_metrics", None): _url_spec(f"{_ARCH_V3_2}/AmazonLookoutforMetrics.svg"),
    ("mxgraph.aws4.lookout_for_vision", None): _url_spec(f"{_ARCH}/AmazonLookoutforVision.svg"),
    ("mxgraph.aws4.machine_learning", None): _url_spec(f"{_CATEGORY}/ArtificialIntelligence.svg", cover_scale=1.3),
    ("mxgraph.aws4.monitron", None): _url_spec(f"{_ARCH}/AmazonMonitron.svg"),
    ("mxgraph.aws4.neuron_ml_sdk", None): _url_spec(f"{_ARCH}/AWSNeuron.svg"),
    ("mxgraph.aws4.nova2", None): _url_spec(f"{_ARCH}/AmazonNova.svg"),
    ("mxgraph.aws4.omics", None): _url_spec(f"{_ARCH}/AWSHealthOmics.svg"),
    ("mxgraph.aws4.panorama", None): _url_spec(f"{_ARCH}/AWSPanorama.svg"),
    ("mxgraph.aws4.personalize", None): _url_spec(f"{_ARCH}/AmazonPersonalize.svg"),
    ("mxgraph.aws4.polly", None): _url_spec(f"{_ARCH}/AmazonPolly.svg"),
    ("mxgraph.aws4.q", None): _url_spec(f"{_ARCH}/AmazonQ.svg"),
    ("mxgraph.aws4.rekognition_2", None): _url_spec(f"{_ARCH}/AmazonRekognition.svg"),
    ("mxgraph.aws4.sagemaker_2", None): _url_spec(f"{_ARCH}/AmazonSageMaker.svg"),
    ("mxgraph.aws4.sagemaker", None): _url_spec(f"{_ARCH}/AmazonSageMakerAI.svg"),
    ("mxgraph.aws4.amazon_sagemaker", None): _url_spec(f"{_ARCH}/AmazonSageMaker.svg"),
    ("mxgraph.aws4.sagemaker_ground_truth", None): _url_spec(f"{_ARCH}/AmazonSageMakerGroundTruth.svg"),
    ("mxgraph.aws4.sagemaker_studio_lab", None): _url_spec(f"{_ARCH}/AmazonSageMakerStudioLab.svg"),
    ("mxgraph.aws4.tensorflow_on_aws", None): _url_spec(f"{_ARCH}/TensorFlowonAWS.svg"),
    ("mxgraph.aws4.textract", None): _url_spec(f"{_ARCH}/AmazonTextract.svg"),
    ("mxgraph.aws4.torchserve", None): _aws4_spec("torchserve", "#01A88D", "#FFFFFF", 70.0, 70.0),
    ("mxgraph.aws4.transcribe", None): _url_spec(f"{_ARCH}/AmazonTranscribe.svg"),
    ("mxgraph.aws4.translate", None): _url_spec(f"{_ARCH}/AmazonTranslate.svg"),
    ("mxgraph.aws4.rekognition_image", None): _url_spec(f"{_RES}/AmazonRekognitionImage.svg"),
    ("mxgraph.aws4.rekognition_video", None): _url_spec(f"{_RES}/AmazonRekognitionVideo.svg"),
    ("mxgraph.aws4.devops_guru_insights", None): _url_spec(f"{_RES}/AmazonDevOpsGuruInsights.svg"),
    ("mxgraph.aws4.sagemaker_canvas", None): _url_spec(f"{_RES}/AmazonSageMakerAICanvas.svg"),
    ("mxgraph.aws4.sagemaker_geospatial_ml", None): _url_spec(f"{_RES}/AmazonSageMakerAIGeospatialML.svg"),
    ("mxgraph.aws4.sagemaker_model", None): _url_spec(f"{_RES}/AmazonSageMakerAIModel.svg"),
    ("mxgraph.aws4.sagemaker_notebook", None): _url_spec(f"{_RES}/AmazonSageMakerAINotebook.svg"),
    ("mxgraph.aws4.sagemaker_shadow_testing", None): _url_spec(f"{_RES}/AmazonSageMakerAIShadowTesting.svg"),
    ("mxgraph.aws4.sagemaker_train", None): _url_spec(f"{_RES}/AmazonSageMakerAITrain.svg"),
    ("mxgraph.aws4.textract_analyze_lending", None): _url_spec(f"{_RES}/AmazonTextractAnalyzeLending.svg"),
    # -------------------------------------------------------------------------
    # AWS / Blockchain
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.blockchain", None): _url_spec(f"{_CATEGORY}/Blockchain.svg", cover_scale=1.3),
    ("mxgraph.aws4.managed_blockchain", None): _url_spec(f"{_ARCH}/AmazonManagedBlockchain.svg"),
    ("mxgraph.aws4.amazon_managed_blockchain", None): _url_spec(f"{_ARCH}/AmazonManagedBlockchain.svg"),
    ("mxgraph.aws4.quantum_ledger_database", None): _url_spec(f"{_ARCH_V3_2}/AmazonQuantumLedgerDatabase.svg"),
    ("mxgraph.aws4.amazon_quantum_ledger_database", None): _url_spec(f"{_ARCH_V3_2}/AmazonQuantumLedgerDatabase.svg"),
    ("mxgraph.aws4.blockchain_resource", None): _url_spec(f"{_RES}/AmazonManagedBlockchainBlockchain.svg"),
    # -------------------------------------------------------------------------
    # AWS / Business Applications
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.business_application", None): _url_spec(f"{_CATEGORY}/BusinessApplications.svg", cover_scale=1.3),
    ("mxgraph.aws4.alexa_for_business", None): _url_spec(f"{_ARCH_V3_2}/AlexaForBusiness.svg"),
    ("mxgraph.aws4.amazon_alexa_for_business", None): _url_spec(f"{_ARCH_V3_2}/AlexaForBusiness.svg"),
    ("mxgraph.aws4.chime", None): _url_spec(f"{_ARCH}/AmazonChime.svg"),
    ("mxgraph.aws4.amazon_chime", None): _url_spec(f"{_ARCH}/AmazonChime.svg"),
    ("mxgraph.aws4.chime_sdk", None): _url_spec(f"{_ARCH}/AmazonChimeSDK.svg"),
    ("mxgraph.aws4.amazon_chime_sdk", None): _url_spec(f"{_ARCH}/AmazonChimeSDK.svg"),
    ("mxgraph.aws4.connect", None): _url_spec(f"{_ARCH}/AmazonConnect.svg"),
    ("mxgraph.aws4.amazon_connect", None): _url_spec(f"{_ARCH}/AmazonConnect.svg"),
    ("mxgraph.aws4.honeycode", None): _aws4_spec("honeycode", "#FFFFFF", "#FFFFFF", 68.0, 68.0),
    ("mxgraph.aws4.pinpoint", None): _url_spec(f"{_ARCH}/AmazonPinpoint.svg"),
    ("mxgraph.aws4.amazon_pinpoint", None): _url_spec(f"{_ARCH}/AmazonPinpoint.svg"),
    ("mxgraph.aws4.simple_email_service", None): _url_spec(f"{_ARCH}/AmazonSimpleEmailService.svg"),
    ("mxgraph.aws4.amazon_simple_email_service", None): _url_spec(f"{_ARCH}/AmazonSimpleEmailService.svg"),
    ("mxgraph.aws4.workdocs", None): _url_spec(f"{_ARCH}/AmazonWorkDocs.svg"),
    ("mxgraph.aws4.amazon_workdocs", None): _url_spec(f"{_ARCH}/AmazonWorkDocs.svg"),
    ("mxgraph.aws4.workmail", None): _url_spec(f"{_ARCH}/AmazonWorkMail.svg"),
    ("mxgraph.aws4.amazon_workmail", None): _url_spec(f"{_ARCH}/AmazonWorkMail.svg"),
    ("mxgraph.aws4.appfabric", None): _url_spec(f"{_ARCH}/AWSAppFabric.svg"),
    ("mxgraph.aws4.aws_appfabric", None): _url_spec(f"{_ARCH}/AWSAppFabric.svg"),
    ("mxgraph.aws4.end_user_messaging", None): _url_spec(f"{_ARCH}/AWSEndUserMessaging.svg"),
    ("mxgraph.aws4.aws_end_user_messaging", None): _url_spec(f"{_ARCH}/AWSEndUserMessaging.svg"),
    ("mxgraph.aws4.supply_chain", None): _url_spec(f"{_ARCH}/AWSSupplyChain.svg"),
    ("mxgraph.aws4.aws_supply_chain", None): _url_spec(f"{_ARCH}/AWSSupplyChain.svg"),
    ("mxgraph.aws4.wickr", None): _url_spec(f"{_ARCH}/AWSWickr.svg"),
    ("mxgraph.aws4.aws_wickr", None): _url_spec(f"{_ARCH}/AWSWickr.svg"),
    ("mxgraph.aws4.pinpoint_journey", None): _url_spec(f"{_RES}/AmazonPinpointJourney.svg"),
    # -------------------------------------------------------------------------
    # AWS / Cloud Financial Management
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.cost_management", None): _url_spec(f"{_CATEGORY}/CloudFinancialManagement.svg", cover_scale=1.3),
    ("mxgraph.aws4.application_cost_profiler", None): _aws4_spec("application cost profiler", "#FFFFFF", "#FFFFFF", 72.0, 72.0),
    ("mxgraph.aws4.budgets_2", None): _url_spec(f"{_ARCH}/AWSBudgets.svg"),
    ("mxgraph.aws4.budgets", None): _url_spec(f"{_ARCH}/AWSBudgets.svg"),
    ("mxgraph.aws4.cost_and_usage_report", None): _url_spec(f"{_ARCH}/AWSCostandUsageReport.svg"),
    ("mxgraph.aws4.cost_explorer", None): _url_spec(f"{_ARCH}/AWSCostExplorer.svg"),
    ("mxgraph.aws4.custom_billing_manager", None): _url_spec(f"{_ARCH}/AWSBillingConductor.svg"),
    ("mxgraph.aws4.billing_conductor", None): _url_spec(f"{_ARCH}/AWSBillingConductor.svg"),
    ("mxgraph.aws4.aws_billing_conductor", None): _url_spec(f"{_ARCH}/AWSBillingConductor.svg"),
    ("mxgraph.aws4.reserved_instance_reporting", None): _url_spec(f"{_ARCH}/ReservedInstanceReporting.svg"),
    ("mxgraph.aws4.savings_plans", None): _url_spec(f"{_ARCH}/SavingsPlans.svg"),
    # -------------------------------------------------------------------------
    # AWS / Compute
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", 'mxgraph.aws4.compute'): _url_spec(f"{_CATEGORY}/Compute.svg", cover_scale=1.3),
    ("mxgraph.aws4.compute", None): _url_spec(f"{_CATEGORY}/Compute.svg", cover_scale=1.3),
    ("mxgraph.aws4.ec2", None): _url_spec(f"{_ARCH}/AmazonEC2.svg"),
    # aws4.xml "auto scaling2" — CDN AmazonEC2AutoScaling.svg fills the arrow/orange opposite to draw.io.
    ("mxgraph.aws4.auto_scaling2", None): _aws4_spec("auto scaling2", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.auto_scaling3", None): _url_spec(f"{_ARCH}/AWSApplicationAutoScaling.svg"),
    ("mxgraph.aws4.bottlerocket", None): _url_spec(f"{_ARCH}/Bottlerocket.svg"),
    ("mxgraph.aws4.lightsail", None): _url_spec(f"{_ARCH}/AmazonLightsail.svg"),
    ("mxgraph.aws4.lightsail_for_research", None): _url_spec(f"{_ARCH}/AmazonLightsailforResearch.svg"),
    ("mxgraph.aws4.app_runner", None): _url_spec(f"{_ARCH}/AWSAppRunner.svg"),
    ("mxgraph.aws4.batch", None): _url_spec(f"{_ARCH}/AWSBatch.svg"),
    ("mxgraph.aws4.compute_optimizer", None): _url_spec(f"{_ARCH}/AWSComputeOptimizer.svg"),
    ("mxgraph.aws4.elastic_beanstalk", None): _url_spec(f"{_ARCH}/AWSElasticBeanstalk.svg"),
    ("mxgraph.aws4.elastic_fabric_adapter", None): _url_spec(f"{_ARCH}/ElasticFabricAdapter.svg"),
    ("mxgraph.aws4.fargate", None): _url_spec(f"{_ARCH}/AWSFargate.svg"),
    ("mxgraph.aws4.ec2_image_builder", None): _url_spec(f"{_ARCH}/AmazonEC2ImageBuilder.svg"),
    ("mxgraph.aws4.elastic_vmware_service", None): _url_spec(f"{_ARCH}/AmazonElasticVMwareService.svg"),
    ("mxgraph.aws4.genomics_cli", None): _url_spec(f"{_AWS_ARCH_SERVICE_WEIBELD_48}/Arch_Amazon-Genomics-CLI_48.svg"),
    ("mxgraph.aws4.resourceicon", 'mxgraph.aws4.lambda'): _url_spec(f"{_ARCH}/AWSLambda.svg"),
    ("mxgraph.aws4.lambda", None): _url_spec(f"{_ARCH}/AWSLambda.svg"),
    ("mxgraph.aws4.lambda_function", None): _url_spec(f"{_RES}/AWSLambdaLambdaFunction.svg"),
    ("mxgraph.aws4.local_zones", None): _url_spec(f"{_ARCH}/AWSLocalZones.svg"),
    ("mxgraph.aws4.nice_dcv", None): _url_spec(f"{_ARCH}/AmazonDCV.svg"),
    ("mxgraph.aws4.nice_enginframe", None): _url_spec(f"{_AWS_ARCH_SERVICE_WEIBELD_48}/Arch_NICE-EnginFrame_48.svg"),
    ("mxgraph.aws4.nitro_enclaves", None): _url_spec(f"{_ARCH}/AWSNitroEnclaves.svg"),
    ("mxgraph.aws4.outposts_family", None): _url_spec(f"{_ARCH}/AWSOutpostsfamily.svg"),
    ("mxgraph.aws4.outposts", None): _url_spec(f"{_ARCH}/AWSOutpostsrack.svg"),
    ("mxgraph.aws4.outposts_1u_and_2u_servers", None): _url_spec(f"{_ARCH}/AWSOutpostsservers.svg"),
    ("mxgraph.aws4.parallel_cluster", None): _url_spec(f"{_ARCH}/AWSParallelCluster.svg"),
    ("mxgraph.aws4.parallel_computing_service", None): _url_spec(f"{_ARCH}/AWSParallelComputingService.svg"),
    ("mxgraph.aws4.serverless_application_repository", None): _url_spec(f"{_ARCH}/AWSServerlessApplicationRepository.svg"),
    ("mxgraph.aws4.simspace_weaver", None): _url_spec(f"{_ARCH}/AWSSimSpaceWeaver.svg"),
    ("mxgraph.aws4.elastic_load_balancing", None): _url_spec(f"{_ARCH}/ElasticLoadBalancing.svg"),
    ("mxgraph.aws4.vmware_cloud_on_aws", None): _url_spec(f"{_AWS_ARCH_SERVICE_WEIBELD_48}/Arch_VMware-Cloud-on-AWS_48.svg"),
    ("mxgraph.aws4.wavelength", None): _url_spec(f"{_ARCH}/AWSWavelength.svg"),
    # EC2 instance family & related tiles (aws4.xml shape names). sample/aws_compute.drawio
    ("mxgraph.aws4.a1_instance", None): _aws4_spec("a1 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ami", None): _aws4_spec("ami", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.application", None): _aws4_spec("application", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.c4_instance", None): _aws4_spec("c4 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.c5_instance", None): _aws4_spec("c5 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.c5a", None): _aws4_spec("c5a", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.c5ad", None): _aws4_spec("c5ad", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.c5d", None): _aws4_spec("c5d", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.c5n_instance", None): _aws4_spec("c5n instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.c6g_instance", None): _aws4_spec("c6g instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.c6gd", None): _aws4_spec("c6gd", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.d2_instance", None): _aws4_spec("d2 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.d3_instance", None): _aws4_spec("d3 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.d3en_instance", None): _aws4_spec("d3en instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.db_on_instance2", None): _aws4_spec("db on instance2", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.deployment", None): _aws4_spec("deployment", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_aws_microservice_extractor_for_net", None): _aws4_spec(
        "ec2 aws microservice extractor for net", "#FFFFFF", "#ED7100", 64.0, 64.0
    ),
    ("mxgraph.aws4.ec2_c6a_instance", None): _aws4_spec("ec2 c6a instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_c6gn_instance", None): _aws4_spec("ec2 c6gn instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_c6i_instance", None): _aws4_spec("ec2 c6i instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_c6in_instance", None): _aws4_spec("ec2 c6in instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_c7g_instance", None): _aws4_spec("ec2 c7g instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_c7gn_instance", None): _aws4_spec("ec2 c7gn instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_dl1_instance", None): _aws4_spec("ec2 dl1 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_g5_instance", None): _aws4_spec("ec2 g5 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_g5g_instance", None): _aws4_spec("ec2 g5g instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_hpc6a_instance", None): _aws4_spec("ec2 hpc6a instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_hpc6id_instance", None): _aws4_spec("ec2 hpc6id instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_i4i_instance", None): _aws4_spec("ec2 i4i instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_im4gn_instance", None): _aws4_spec("ec2 im4gn instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_inf2_instance", None): _aws4_spec("ec2 inf2 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_is4gen_instance", None): _aws4_spec("ec2 is4gen instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_m1_mac_instance", None): _aws4_spec("ec2 m1 mac instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_m6i_instance", None): _aws4_spec("ec2 m6i instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_m6idn_instance", None): _aws4_spec("ec2 m6idn instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_m6in_instance", None): _aws4_spec("ec2 m6in instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_p4de_instance", None): _aws4_spec("ec2 p4de instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_r6a_instance", None): _aws4_spec("ec2 r6a instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_r6i_instance", None): _aws4_spec("ec2 r6i instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_r6idn_instance", None): _aws4_spec("ec2 r6idn instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_r6in_instance", None): _aws4_spec("ec2 r6in instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_r7iz_instance", None): _aws4_spec("ec2 r7iz instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_trn1_instance", None): _aws4_spec("ec2 trn1 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_vt1_instance", None): _aws4_spec("ec2 vt1 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_x2gd_instance", None): _aws4_spec("ec2 x2gd instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_x2idn_instance", None): _aws4_spec("ec2 x2idn instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_x2iedn_instance", None): _aws4_spec("ec2 x2iedn instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.ec2_x2iezn_instance", None): _aws4_spec("ec2 x2iezn instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.elastic_ip_address", None): _aws4_spec("elastic ip address", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.f1_instance", None): _aws4_spec("f1 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.g3_instance", None): _aws4_spec("g3 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.g4ad_instance", None): _aws4_spec("g4ad instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.h1_instance", None): _aws4_spec("h1 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.habana_gaudi", None): _aws4_spec("habana gaudi", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.high_memory_instance", None): _aws4_spec("high memory instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.i2", None): _aws4_spec("i2", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.i3_instance", None): _aws4_spec("i3 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.i3en", None): _aws4_spec("i3en", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.inf1", None): _aws4_spec("inf1", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.inferentia", None): _aws4_spec("inferentia", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.instance2", None): _aws4_spec("instance2", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.instance_with_cloudwatch2", None): _aws4_spec(
        "instance with cloudwatch2", "#FFFFFF", "#ED7100", 64.0, 64.0
    ),
    ("mxgraph.aws4.instances", None): _aws4_spec("instances", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.m4_instance", None): _aws4_spec("m4 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.m5a_instance", None): _aws4_spec("m5a instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.m5d_instance", None): _aws4_spec("m5d instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.mac_instance", None): _aws4_spec("mac instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.optimized_instance", None): _aws4_spec("optimized instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.p2_instance", None): _aws4_spec("p2 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.p3_instance", None): _aws4_spec("p3 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.p3dn_instance", None): _aws4_spec("p3dn instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.p4_instance", None): _aws4_spec("p4 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.r4_instance", None): _aws4_spec("r4 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.r5_instance", None): _aws4_spec("r5 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.r5a_instance", None): _aws4_spec("r5a instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.r5ad_instance", None): _aws4_spec("r5ad instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.r5b_instance", None): _aws4_spec("r5b instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.r5d_instance", None): _aws4_spec("r5d instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.r5gd_instance", None): _aws4_spec("r5gd instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.r5n_instance", None): _aws4_spec("r5n instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.r6g_instance", None): _aws4_spec("r6g instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.rdn_instance", None): _aws4_spec("rdn instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.rescue", None): _aws4_spec("rescue", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.spot_instance", None): _aws4_spec("spot instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.t2_instance", None): _aws4_spec("t2 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.t3_instance", None): _aws4_spec("t3 instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.t3a_instance", None): _aws4_spec("t3a instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.t4g_instance", None): _aws4_spec("t4g instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.trainium_instance", None): _aws4_spec("trainium instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.x1_instance2", None): _aws4_spec("x1 instance2", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.x1e_instance", None): _aws4_spec("x1e instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    ("mxgraph.aws4.z1d_instance", None): _aws4_spec("z1d instance", "#FFFFFF", "#ED7100", 64.0, 64.0),
    # -------------------------------------------------------------------------
    # AWS / Business Applications
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.quick_suite"): _url_spec(f"{_ARCH}/AmazonQuickSuite.svg"),
    # -------------------------------------------------------------------------
    # AWS / Contact Center
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.contact_center"): _url_spec(f"{_CATEGORY}/CustomerExperience.svg", cover_scale=1.3),
    # -------------------------------------------------------------------------
    # AWS / Containers
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.containers"): _url_spec(f"{_CATEGORY}/Containers.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.ecs_anywhere"): _url_spec(f"{_ARCH}/AmazonECSAnywhere.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.eks_anywhere"): _url_spec(f"{_ARCH}/AmazonEKSAnywhere.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.eks_distro"): _url_spec(f"{_ARCH}/AmazonEKSDistro.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.eks"): _url_spec(f"{_ARCH}/AmazonElasticKubernetesService.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.ecr"): _url_spec(f"{_ARCH}/AmazonElasticContainerRegistry.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.ecs"): _url_spec(f"{_ARCH}/AmazonElasticContainerService.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.red_hat_openshift"): _url_spec(f"{_ARCH}/RedHatOpenShiftServiceonAWS.svg"),
    ("mxgraph.aws4.ecs_copilot_cli", None): _url_spec(f"{_RES}/AmazonElasticContainerServiceCopiIoTCLI.svg"),
    ("mxgraph.aws4.registry", None): _url_spec(f"{_RES}/AmazonElasticContainerRegistryRegistry.svg"),
    ("mxgraph.aws4.container_registry_image", None): _url_spec(f"{_RES}/AmazonElasticContainerRegistryImage.svg"),
    ("mxgraph.aws4.container_1", None): _url_spec(f"{_RES}/AmazonElasticContainerServiceContainer1.svg"),
    ("mxgraph.aws4.container_2", None): _url_spec(f"{_RES}/AmazonElasticContainerServiceContainer2.svg"),
    ("mxgraph.aws4.container_3", None): _url_spec(f"{_RES}/AmazonElasticContainerServiceContainer3.svg"),
    ("mxgraph.aws4.ecs_service_connect", None): _url_spec(f"{_RES}/AmazonElasticContainerServiceECSServiceConnect.svg"),
    ("mxgraph.aws4.ecs_service", None): _url_spec(f"{_RES}/AmazonElasticContainerServiceService.svg"),
    ("mxgraph.aws4.ecs_task", None): _url_spec(f"{_RES}/AmazonElasticContainerServiceTask.svg"),
    ("mxgraph.aws4.eks_on_outposts", None): _url_spec(f"{_RES}/AmazonElasticKubernetesServiceEKSonOutposts.svg"),
    # -------------------------------------------------------------------------
    # AWS / Customer Enablement
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.customer_enablement"): _url_spec(f"{_CATEGORY}/CustomerEnablement.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.activate"): _url_spec(f"{_ARCH}/AWSActivate.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.iq"): _url_spec(f"{_ARCH}/AWSIQ.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.managed_services"): _url_spec(f"{_ARCH}/AWSManagedServices.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.professional_services"): _url_spec(f"{_ARCH}/AWSProfessionalServices.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.repost"): _url_spec(f"{_ARCH}/AWSrePost.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.repost_private"): _url_spec(f"{_ARCH}/AWSrePostPrivate.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.support"): _url_spec(f"{_ARCH}/AWSSupport.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.training_certification"): _url_spec(f"{_ARCH}/AWSTrainingCertification.svg"),
    # -------------------------------------------------------------------------
    # AWS / Database
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.database"): _url_spec(f"{_CATEGORY}/Databases.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.aurora"): _url_spec(f"{_ARCH}/AmazonAurora.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.documentdb_with_mongodb_compatibility"): _url_spec(f"{_ARCH}/AmazonDocumentDB.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.elasticache"): _url_spec(f"{_ARCH}/AmazonElastiCache.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.managed_apache_cassandra_service"): _url_spec(f"{_ARCH}/AmazonKeyspaces.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.neptune"): _url_spec(f"{_ARCH}/AmazonNeptune.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.rds"): _url_spec(f"{_ARCH}/AmazonRDS.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.timestream"): _url_spec(f"{_ARCH}/AmazonTimestream.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.database_migration_service"): _url_spec(f"{_ARCH}/AWSDatabaseMigrationService.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.oracle_database_at_aws"): _url_spec(f"{_ARCH}/OracleDatabaseatAWS.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.keyspaces"): _url_spec(f"{_ARCH}/AmazonKeyspaces.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.memorydb_for_redis"): _url_spec(f"{_ARCH}/AmazonMemoryDB.svg"),
    ("mxgraph.aws4.attribute", None): _url_spec(f"{_RES}/AmazonDynamoDBAttribute.svg"),
    ("mxgraph.aws4.attributes", None): _url_spec(f"{_RES}/AmazonDynamoDBAttributes.svg"),
    ("mxgraph.aws4.aurora_instance", None): _url_spec(f"{_RES}/AmazonAuroraInstance.svg"),
    ("mxgraph.aws4.aurora_instance_alt", None): _url_spec(f"{_RES}/AmazonAuroraAmazonAuroraInstancealternate.svg"),
    ("mxgraph.aws4.rds_instance", None): _url_spec(f"{_RES}/AmazonAuroraAmazonRDSInstance.svg"),
    ("mxgraph.aws4.rds_instance_alt", None): _url_spec(f"{_RES}/AmazonAuroraAmazonRDSInstanceAternate.svg"),
    ("mxgraph.aws4.rds_mariadb_instance", None): _url_spec(f"{_RES}/AmazonAuroraMariaDBInstance.svg"),
    ("mxgraph.aws4.rds_mariadb_instance_alt", None): _url_spec(f"{_RES}/AmazonAuroraMariaDBInstanceAlternate.svg"),
    ("mxgraph.aws4.rds_mysql_instance", None): _url_spec(f"{_RES}/AmazonAuroraMySQLInstance.svg"),
    ("mxgraph.aws4.rds_mysql_instance_alt", None): _url_spec(f"{_RES}/AmazonAuroraMySQLInstanceAlternate.svg"),
    ("mxgraph.aws4.rds_oracle_instance", None): _url_spec(f"{_RES}/AmazonAuroraOracleInstance.svg"),
    ("mxgraph.aws4.rds_oracle_instance_alt", None): _url_spec(f"{_RES}/AmazonAuroraOracleInstanceAlternate.svg"),
    ("mxgraph.aws4.rds_piops", None): _url_spec(f"{_RES}/AmazonAuroraPIOPSInstance.svg"),
    ("mxgraph.aws4.rds_postgresql_instance", None): _url_spec(f"{_RES}/AmazonAuroraPostgreSQLInstance.svg"),
    ("mxgraph.aws4.rds_postgresql_instance_alt", None): _url_spec(f"{_RES}/AmazonAuroraPostgreSQLInstanceAlternate.svg"),
    ("mxgraph.aws4.rds_proxy", None): _url_spec(f"{_RES}/AmazonRDSProxyInstance.svg"),
    ("mxgraph.aws4.rds_proxy_alt", None): _url_spec(f"{_RES}/AmazonRDSProxyInstanceAlternate.svg"),
    ("mxgraph.aws4.rds_sql_server_instance", None): _url_spec(f"{_RES}/AmazonAuroraSQLServerInstance.svg"),
    ("mxgraph.aws4.rds_sql_server_instance_alt", None): _url_spec(f"{_RES}/AmazonAuroraSQLServerInstanceAlternate.svg"),
    ("mxgraph.aws4.documentdb_elastic_clusters", None): _url_spec(f"{_RES}/AmazonDocumentDBElasticClusters.svg"),
    ("mxgraph.aws4.dynamodb_dax", None): _url_spec(f"{_RES}/AmazonDynamoDBAmazonDynamoDBAccelerator.svg"),
    ("mxgraph.aws4.global_secondary_index", None): _url_spec(f"{_RES}/AmazonDynamoDBGlobalsecondaryindex.svg"),
    ("mxgraph.aws4.item", None): _url_spec(f"{_RES}/AmazonDynamoDBItem.svg"),
    ("mxgraph.aws4.items", None): _url_spec(f"{_RES}/AmazonDynamoDBItems.svg"),
    ("mxgraph.aws4.dynamodb_standard_access_table_class", None): _url_spec(f"{_RES}/AmazonDynamoDBStandardAccessTableClass.svg"),
    ("mxgraph.aws4.dynamodb_standard_infrequent_access_table_class", None): _url_spec(f"{_RES}/AmazonDynamoDBStandardInfrequentAccessTableClass.svg"),
    ("mxgraph.aws4.dynamodb_stream", None): _url_spec(f"{_RES}/AmazonDynamoDBStream.svg"),
    ("mxgraph.aws4.table", None): _url_spec(f"{_RES}/AmazonDynamoDBTable.svg"),
    ("mxgraph.aws4.cache_node", None): _url_spec(f"{_RES}/AmazonElastiCacheCacheNode.svg"),
    ("mxgraph.aws4.elasticache_for_memcached", None): _url_spec(f"{_RES}/AmazonElastiCacheElastiCacheforMemcached.svg"),
    ("mxgraph.aws4.elasticache_for_redis", None): _url_spec(f"{_RES}/AmazonElastiCacheElastiCacheforRedis.svg"),
    ("mxgraph.aws4.elasticache_for_valkey", None): _url_spec(f"{_RES}/AmazonElastiCacheElastiCacheforValkey.svg"),
    ("mxgraph.aws4.rds_blue_green_deployments", None): _url_spec(f"{_RES}/AmazonRDSBlueGreenDeployments.svg"),
    ("mxgraph.aws4.rds_multi_az", None): _url_spec(f"{_RES}/AmazonRDSMultiAZ.svg"),
    ("mxgraph.aws4.rds_optimized_writes", None): _url_spec(f"{_RES}/AmazonRDSOptimizedWrites.svg"),
    ("mxgraph.aws4.rds_trusted_language_extensions_for_postgresql", None): _url_spec(f"{_RES}/AmazonRDSTrustedLanguageExtensionsforPostgreSQL.svg"),
    ("mxgraph.aws4.rds_multi_az_db_cluster", None): _url_spec(f"{_RES}/AmazonRDSMultiAZDBCluster.svg"),
    ("mxgraph.aws4.database_migration_workflow_job", None): _url_spec(f"{_RES}/AWSDatabaseMigrationServiceDatabasemigrationworkfloworjob.svg"),
    # -------------------------------------------------------------------------
    # AWS / Developer Tools
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.developer_tools"): _url_spec(f"{_CATEGORY}/DeveloperTools.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.codecatalyst"): _url_spec(f"{_ARCH}/AmazonCodeCatalyst.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.cloud9"): _url_spec(f"{_ARCH}/AWSCloud9.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.cloud_control_api"): _url_spec(f"{_ARCH}/AWSCloudControlAPI.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.cloud_development_kit"): _url_spec(f"{_ARCH}/AWSCloudDevelopmentKit.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.cloudshell"): _url_spec(f"{_ARCH}/AWSCloudShell.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.codeartifact"): _url_spec(f"{_ARCH}/AWSCodeArtifact.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.codebuild"): _url_spec(f"{_ARCH}/AWSCodeBuild.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.codecommit"): _url_spec(f"{_ARCH}/AWSCodeCommit.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.codedeploy"): _url_spec(f"{_ARCH}/AWSCodeDeploy.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.codepipeline"): _url_spec(f"{_ARCH}/AWSCodePipeline.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.command_line_interface"): _url_spec(f"{_ARCH}/AWSCommandLineInterface.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.fault_injection_simulator"): _url_spec(f"{_ARCH}/AWSFaultInjectionService.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.corretto"): _url_spec(f"{_ARCH}/AmazonCorretto.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.application_composer"): _url_spec(f"{_ARCH}/AWSInfrastructureComposer.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.tools_and_sdks"): _url_spec(f"{_ARCH}/AWSToolsandSDKs.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.xray"): _url_spec(f"{_ARCH}/AWSXRay.svg"),
    ("mxgraph.aws4.cloud9", None): _url_spec(f"{_RES}/AWSCloud9Cloud9.svg"),
    # -------------------------------------------------------------------------
    # AWS / End User Computing
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.desktop_and_app_streaming"): _url_spec(f"{_CATEGORY}/EndUserComputing.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.workspaces"): _url_spec(f"{_ARCH}/AmazonWorkSpaces.svg"),
    # -------------------------------------------------------------------------
    # AWS / Front End Web Mobile
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.mobile"): _url_spec(f"{_CATEGORY}/FrontEndWebMobile.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.amplify"): _url_spec(f"{_ARCH}/AWSAmplify.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.device_farm"): _url_spec(f"{_ARCH}/AWSDeviceFarm.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.location_service"): _url_spec(f"{_ARCH}/AmazonLocationService.svg"),
    ("mxgraph.aws4.location_service_geofence", None): _url_spec(f"{_RES}/AmazonLocationServiceGeofence.svg"),
    ("mxgraph.aws4.location_service_map", None): _url_spec(f"{_RES}/AmazonLocationServiceMap.svg"),
    ("mxgraph.aws4.location_service_place", None): _url_spec(f"{_RES}/AmazonLocationServicePlace.svg"),
    ("mxgraph.aws4.location_service_routes", None): _url_spec(f"{_RES}/AmazonLocationServiceRoutes.svg"),
    ("mxgraph.aws4.location_service_track", None): _url_spec(f"{_RES}/AmazonLocationServiceTrack.svg"),
    ("mxgraph.aws4.amplify_aws_amplify_studio", None): _url_spec(f"{_RES}/AWSAmplifyAWSAmplifyStudio.svg"),
    # -------------------------------------------------------------------------
    # AWS / Games
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.games"): _url_spec(f"{_CATEGORY}/Games.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.gamelift_2"): _url_spec(f"{_ARCH}/AmazonGameLiftServers.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.gamelift_streams"): _url_spec(f"{_ARCH}/AmazonGameLiftStreams.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.open_3d_engine_2"): _url_spec(f"{_ARCH}/Open3DEngine.svg"),
    # -------------------------------------------------------------------------
    # AWS / Internet Of Things
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.internet_of_things"): _url_spec(f"{_CATEGORY}/InternetofThings.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.freertos"): _url_spec(f"{_ARCH}/FreeRTOS.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.iot_core"): _url_spec(f"{_ARCH}/AWSIoTCore.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.iot_device_defender"): _url_spec(f"{_ARCH}/AWSIoTDeviceDefender.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.iot_device_management"): _url_spec(f"{_ARCH}/AWSIoTDeviceManagement.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.iot_events"): _url_spec(f"{_ARCH}/AWSIoTEvents.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.iot_expresslink"): _url_spec(f"{_ARCH}/AWSIoTExpressLink.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.iot_fleetwise"): _url_spec(f"{_ARCH}/AWSIoTFleetWise.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.greengrass"): _url_spec(f"{_ARCH}/AWSIoTGreengrass.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.iot_sitewise"): _url_spec(f"{_ARCH}/AWSIoTSiteWise.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.iot_twinmaker"): _url_spec(f"{_ARCH}/AWSIoTTwinMaker.svg"),
    ("mxgraph.aws4.iot_lorawan_protocol", None): _url_spec(f"{_RES}/AWSIoTLoRaWANProtocol.svg"),
    ("mxgraph.aws4.iot_sailboat", None): _url_spec(f"{_RES}/AWSIoTSailboat.svg"),
    ("mxgraph.aws4.sensor", None): _url_spec(f"{_RES}/AWSIoTSensor.svg"),
    ("mxgraph.aws4.iot_core_device_advisor", None): _url_spec(f"{_RES}/AWSIoTCoreDeviceAdvisor.svg"),
    ("mxgraph.aws4.iot_core_device_location", None): _url_spec(f"{_RES}/AWSIoTCoreDeviceLocation.svg"),
    ("mxgraph.aws4.notebook", None): _url_spec(f"{_RES}/AmazonSageMakerAINotebook.svg"),
    ("mxgraph.aws4.connector", None): _url_spec(f"{_RES}/AWSIoTGreengrassConnector.svg"),
    ("mxgraph.aws4.iot_greengrass_interprocess_communication", None): _url_spec(f"{_RES}/AWSIoTGreengrassInterprocessCommunication.svg"),
    ("mxgraph.aws4.iot_greengrass_protocol", None): _url_spec(f"{_RES}/AWSIoTGreengrassProtocol.svg"),
    ("mxgraph.aws4.iot_greengrass_recipe", None): _url_spec(f"{_RES}/AWSIoTGreengrassRecipe.svg"),
    ("mxgraph.aws4.iot_greengrass_stream_manager", None): _url_spec(f"{_RES}/AWSIoTGreengrassStreamManager.svg"),
    ("mxgraph.aws4.action", None): _url_spec(f"{_RES}/AWSIoTAction.svg"),
    ("mxgraph.aws4.actuator", None): _url_spec(f"{_RES}/AWSIoTActuator.svg"),
    ("mxgraph.aws4.alexa_voice_service_2", None): _url_spec(f"{_RES}/AWSIoTAlexaVoiceService.svg"),
    ("mxgraph.aws4.alexa_enabled_device_2", None): _url_spec(f"{_RES}/AWSIoTAlexaEnabledDevice.svg"),
    ("mxgraph.aws4.alexa_skill", None): _url_spec(f"{_RES}/AWSIoTAlexaSkill.svg"),
    ("mxgraph.aws4.bank", None): _url_spec(f"{_RES}/AWSIoTThingBank.svg"),
    ("mxgraph.aws4.bicycle", None): _url_spec(f"{_RES}/AWSIoTThingBicycle.svg"),
    ("mxgraph.aws4.camera", None): _url_spec(f"{_RES}/AWSIoTThingCamera.svg"),
    ("mxgraph.aws4.car", None): _url_spec(f"{_RES}/AWSIoTThingCar.svg"),
    ("mxgraph.aws4.cart", None): _url_spec(f"{_RES}/AWSIoTThingCart.svg"),
    ("mxgraph.aws4.certificate_manager", None): _url_spec(f"{_RES}/AWSIoTCertificate.svg"),
    ("mxgraph.aws4.coffee_pot", None): _url_spec(f"{_RES}/AWSIoTThingCoffeePot.svg"),
    ("mxgraph.aws4.desired_state", None): _url_spec(f"{_RES}/AWSIoTDesiredState.svg"),
    ("mxgraph.aws4.iot_device_gateway", None): _url_spec(f"{_RES}/AWSIoTDeviceGateway.svg"),
    ("mxgraph.aws4.iot_device_jobs_resource", None): _url_spec(f"{_RES}/AWSIoTDeviceDefenderIoTDeviceJobs.svg"),
    ("mxgraph.aws4.iot_device_management_fleet", None): _url_spec(f"{_RES}/AWSIoTDeviceManagementFleetHub.svg"),
    ("mxgraph.aws4.iot_device_tester", None): _url_spec(f"{_RES}/AWSIoTDeviceTester.svg"),
    ("mxgraph.aws4.iot_greengrass_artifact", None): _url_spec(f"{_RES}/AWSIoTGreengrassArtifact.svg"),
    ("mxgraph.aws4.iot_greengrass_component", None): _url_spec(f"{_RES}/AWSIoTGreengrassComponent.svg"),
    ("mxgraph.aws4.iot_greengrass_component_machine_learning", None): _url_spec(f"{_RES}/AWSIoTGreengrassComponentMachineLearning.svg"),
    ("mxgraph.aws4.iot_greengrass_component_nucleus", None): _url_spec(f"{_RES}/AWSIoTGreengrassComponentNucleus.svg"),
    ("mxgraph.aws4.iot_greengrass_component_private", None): _url_spec(f"{_RES}/AWSIoTGreengrassComponentPrivate.svg"),
    ("mxgraph.aws4.iot_greengrass_component_public", None): _url_spec(f"{_RES}/AWSIoTGreengrassComponentPublic.svg"),
    ("mxgraph.aws4.door_lock", None): _url_spec(f"{_RES}/AWSIoTThingDoorLock.svg"),
    ("mxgraph.aws4.echo", None): _url_spec(f"{_RES}/AWSIoTEcho.svg"),
    ("mxgraph.aws4.factory", None): _url_spec(f"{_RES}/AWSIoTThingFactory.svg"),
    ("mxgraph.aws4.firetv", None): _url_spec(f"{_RES}/AWSIoTFireTV.svg"),
    ("mxgraph.aws4.firetv_stick", None): _url_spec(f"{_RES}/AWSIoTFireTVStick.svg"),
    ("mxgraph.aws4.generic", None): _url_spec(f"{_RES}/AWSIoTThingGeneric.svg"),
    ("mxgraph.aws4.hardware_board", None): _url_spec(f"{_RES}/AWSIoTHardwareBoard.svg"),
    ("mxgraph.aws4.house", None): _url_spec(f"{_RES}/AWSIoTThingHouse.svg"),
    ("mxgraph.aws4.http2_protocol", None): _url_spec(f"{_RES}/AWSIoTHTTP2Protocol.svg"),
    ("mxgraph.aws4.http_protocol", None): _url_spec(f"{_RES}/AWSIoTHTTPProtocol.svg"),
    ("mxgraph.aws4.iot_certificate", None): _url_spec(f"{_RES}/AWSIoTCertificate.svg"),
    ("mxgraph.aws4.lightbulb", None): _url_spec(f"{_RES}/AWSIoTThingbulb.svg"),
    ("mxgraph.aws4.medical_emergency", None): _url_spec(f"{_RES}/AWSIoTThingMedicalEmergency.svg"),
    ("mxgraph.aws4.mqtt_protocol", None): _url_spec(f"{_RES}/AWSIoTMQTTProtocol.svg"),
    ("mxgraph.aws4.iot_sitewise_asset", None): _url_spec(f"{_RES}/AWSIoTSiteWiseAsset.svg"),
    ("mxgraph.aws4.iot_sitewise_asset_hierarchy", None): _url_spec(f"{_RES}/AWSIoTSiteWiseAssetHierarchy.svg"),
    ("mxgraph.aws4.iot_sitewise_asset_model", None): _url_spec(f"{_RES}/AWSIoTSiteWiseAssetModel.svg"),
    ("mxgraph.aws4.iot_sitewise_asset_properties", None): _url_spec(f"{_RES}/AWSIoTSiteWiseAssetProperties.svg"),
    ("mxgraph.aws4.iot_sitewise_data_streams", None): _url_spec(f"{_RES}/AWSIoTSiteWiseDataStreams.svg"),
    ("mxgraph.aws4.iot_over_the_air_update", None): _url_spec(f"{_RES}/AWSIoTOverAirUpdate.svg"),
    ("mxgraph.aws4.police_emergency", None): _url_spec(f"{_RES}/AWSIoTThingPoliceEmergency.svg"),
    ("mxgraph.aws4.policy", None): _url_spec(f"{_RES}/AWSIoTPolicy.svg"),
    ("mxgraph.aws4.reported_state", None): _url_spec(f"{_RES}/AWSIoTReportedState.svg"),
    ("mxgraph.aws4.servo", None): _url_spec(f"{_RES}/AWSIoTServo.svg"),
    ("mxgraph.aws4.shadow", None): _url_spec(f"{_RES}/AWSIoTShadow.svg"),
    ("mxgraph.aws4.simulator", None): _url_spec(f"{_RES}/AWSIoTSimulator.svg"),
    ("mxgraph.aws4.iot_thing_freertos_device", None): _url_spec(f"{_RES}/AWSIoTThingFreeRTOSDevice.svg"),
    ("mxgraph.aws4.iot_thing_humidity_sensor", None): _url_spec(f"{_RES}/AWSIoTThingHumiditySensor.svg"),
    ("mxgraph.aws4.iot_thing_industrial_pc", None): _url_spec(f"{_RES}/AWSIoTThingIndustrialPC.svg"),
    ("mxgraph.aws4.iot_thing_plc", None): _url_spec(f"{_RES}/AWSIoTThingPLC.svg"),
    ("mxgraph.aws4.iot_thing_relay", None): _url_spec(f"{_RES}/AWSIoTThingRelay.svg"),
    ("mxgraph.aws4.iot_thing_stacklight", None): _url_spec(f"{_RES}/AWSIoTThingStacklight.svg"),
    ("mxgraph.aws4.iot_thing_temperature_humidity_sensor", None): _url_spec(f"{_RES}/AWSIoTThingTemperatureHumiditySensor.svg"),
    ("mxgraph.aws4.iot_thing_temperature_sensor", None): _url_spec(f"{_RES}/AWSIoTThingTemperatureSensor.svg"),
    ("mxgraph.aws4.iot_thing_temperature_vibration_sensor", None): _url_spec(f"{_RES}/AWSIoTThingTemperatureVibrationSensor.svg"),
    ("mxgraph.aws4.iot_thing_vibration_sensor", None): _url_spec(f"{_RES}/AWSIoTThingVibrationSensor.svg"),
    ("mxgraph.aws4.thermostat", None): _url_spec(f"{_RES}/AWSIoTThingThermostat.svg"),
    ("mxgraph.aws4.topic_2", None): _url_spec(f"{_RES}/AWSIoTTopic.svg"),
    ("mxgraph.aws4.travel", None): _url_spec(f"{_RES}/AWSIoTThingTravel.svg"),
    ("mxgraph.aws4.utility", None): _url_spec(f"{_RES}/AWSIoTThingUtility.svg"),
    ("mxgraph.aws4.windfarm", None): _url_spec(f"{_RES}/AWSIoTThingWindfarm.svg"),
    # -------------------------------------------------------------------------
    # AWS / Artificial Intelligence
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.bedrock_agentcore"): _url_spec(f"{_ARCH}/AmazonBedrockAgentCore.svg"),
    # -------------------------------------------------------------------------
    # AWS / Management Governance
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.management_and_governance"): _url_spec(f"{_CATEGORY}/ManagementTools.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.multicloud_and_hybrid"): _url_spec(f"{_CATEGORY}/MulticloudandHybrid.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.cloudwatch_2"): _url_spec(f"{_ARCH}/AmazonCloudWatch.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.managed_service_for_grafana"): _url_spec(f"{_ARCH}/AmazonManagedGrafana.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.managed_service_for_prometheus"): _url_spec(f"{_ARCH}/AmazonManagedServiceforPrometheus.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.app_config"): _url_spec(f"{_ARCH}/AWSAppConfig.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.app_wizard"): _url_spec(f"{_ARCH}/AWSLaunchWizard.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.application_auto_scaling"): _url_spec(f"{_ARCH}/AWSApplicationAutoScaling.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.autoscaling"): _url_spec(f"{_ARCH}/AWSAutoScaling.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.backint_agent"): _url_spec(f"{_ARCH}/AWSBackintAgent.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.chatbot"): _url_spec(f"{_ARCH}/AWSChatbot.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.cloudformation"): _url_spec(f"{_ARCH}/AWSCloudFormation.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.codeguru"): _url_spec(f"{_ARCH}/AmazonCodeGuru.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.control_tower"): _url_spec(f"{_ARCH}/AWSControlTower.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.devops_agent"): _url_spec(f"{_ARCH}/AWSDevOpsAgent.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.distro_for_opentelemetry"): _url_spec(f"{_ARCH}/AWSDistroforOpenTelemetry.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.license_manager"): _url_spec(f"{_ARCH}/AWSLicenseManager.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.management_console"): _url_spec(f"{_ARCH}/AWSManagementConsole.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.console_mobile_application"): _url_spec(f"{_ARCH}/AWSConsoleMobileApplication.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.organizations"): _url_spec(f"{_ARCH}/AWSOrganizations.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.personal_health_dashboard"): _url_spec(f"{_ARCH}/AWSHealthDashboard.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.partner_central"): _url_spec(f"{_ARCH}/AWSPartnerCentral.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.proton"): _url_spec(f"{_ARCH}/AWSProton.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.resilience_hub"): _url_spec(f"{_ARCH}/AWSResilienceHub.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.resource_explorer"): _url_spec(f"{_ARCH}/AWSResourceExplorer.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.service_catalog"): _url_spec(f"{_ARCH}/AWSServiceCatalog.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.service_management_connector"): _url_spec(f"{_ARCH}/AWSServiceManagementConnector.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.systems_manager"): _url_spec(f"{_ARCH}/AWSSystemsManager.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.telco_network_builder"): _url_spec(f"{_ARCH}/AWSTelcoNetworkBuilder.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.trusted_advisor"): _url_spec(f"{_ARCH}/AWSTrustedAdvisor.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.user_notifications"): _url_spec(f"{_ARCH}/AWSUserNotifications.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.well_architect_tool"): _url_spec(f"{_ARCH}/AWSWellArchitectedTool.svg"),
    ("mxgraph.aws4.alarm", None): _url_spec(f"{_RES}/AmazonCloudWatchAlarm.svg"),
    ("mxgraph.aws4.cloudwatch_cross_account_observability", None): _url_spec(f"{_RES}/AmazonCloudWatchCrossaccountObservability.svg"),
    ("mxgraph.aws4.cloudwatch_data_protection", None): _url_spec(f"{_RES}/AmazonCloudWatchDataProtection.svg"),
    ("mxgraph.aws4.cloudwatch_evidently", None): _url_spec(f"{_RES}/AmazonCloudWatchEvidently.svg"),
    ("mxgraph.aws4.cloudwatch_logs", None): _url_spec(f"{_RES}/AmazonCloudWatchLogs.svg"),
    ("mxgraph.aws4.cloudwatch_metrics_insights", None): _url_spec(f"{_RES}/AmazonCloudWatchMetricsInsights.svg"),
    ("mxgraph.aws4.cloudwatch_rum", None): _url_spec(f"{_RES}/AmazonCloudWatchRUM.svg"),
    ("mxgraph.aws4.cloudwatch_synthetics", None): _url_spec(f"{_RES}/AmazonCloudWatchSynthetics.svg"),
    ("mxgraph.aws4.change_set", None): _url_spec(f"{_RES}/AWSCloudFormationChangeSet.svg"),
    ("mxgraph.aws4.stack", None): _url_spec(f"{_RES}/AWSCloudFormationStack.svg"),
    ("mxgraph.aws4.cloudtrail_cloudtrail_lake", None): _url_spec(f"{_RES}/AWSCloudTrailCloudTrailLake.svg"),
    ("mxgraph.aws4.license_manager_license_blending", None): _url_spec(f"{_RES}/AWSLicenseManagerLicenseBlending.svg"),
    ("mxgraph.aws4.license_manager_application_discovery", None): _url_spec(f"{_RES}/AWSLicenseManagerApplicationDiscovery.svg"),
    ("mxgraph.aws4.organizations_account2", None): _url_spec(f"{_RES}/AWSOrganizationsAccount.svg"),
    ("mxgraph.aws4.organizations_management_account2", None): _url_spec(f"{_RES}/AWSOrganizationsManagementAccount.svg"),
    ("mxgraph.aws4.organizations_organizational_unit2", None): _url_spec(f"{_RES}/AWSOrganizationsOrganizationalUnit.svg"),
    ("mxgraph.aws4.systems_manager_application_manager", None): _url_spec(f"{_RES}/AWSSystemsManagerApplicationManager.svg"),
    ("mxgraph.aws4.systems_manager_change_calendar", None): _url_spec(f"{_RES}/AWSSystemsManagerChangeCalendar.svg"),
    ("mxgraph.aws4.systems_manager_change_manager", None): _url_spec(f"{_RES}/AWSSystemsManagerChangeManager.svg"),
    ("mxgraph.aws4.systems_manager_compliance", None): _url_spec(f"{_RES}/AWSSystemsManagerCompliance.svg"),
    ("mxgraph.aws4.systems_manager_distributor", None): _url_spec(f"{_RES}/AWSSystemsManagerDistributor.svg"),
    ("mxgraph.aws4.shield_shield_advanced", None): _url_spec(f"{_RES}/AWSShieldAWSShieldAdvanced.svg"),
    ("mxgraph.aws4.automation", None): _url_spec(f"{_RES}/AWSSystemsManagerAutomation.svg"),
    ("mxgraph.aws4.systems_manager_incident_manager", None): _url_spec(f"{_RES}/AWSSystemsManagerIncidentManager.svg"),
    ("mxgraph.aws4.inventory", None): _url_spec(f"{_RES}/AWSSystemsManagerInventory.svg"),
    ("mxgraph.aws4.maintenance_windows", None): _url_spec(f"{_RES}/AWSSystemsManagerMaintenanceWindows.svg"),
    ("mxgraph.aws4.parameter_store", None): _url_spec(f"{_RES}/AWSSystemsManagerParameterStore.svg"),
    ("mxgraph.aws4.patch_manager", None): _url_spec(f"{_RES}/AWSSystemsManagerPatchManager.svg"),
    ("mxgraph.aws4.run_command", None): _url_spec(f"{_RES}/AWSSystemsManagerRunCommand.svg"),
    ("mxgraph.aws4.systems_manager_session_manager", None): _url_spec(f"{_RES}/AWSSystemsManagerSessionManager.svg"),
    ("mxgraph.aws4.state_manager", None): _url_spec(f"{_RES}/AWSSystemsManagerStateManager.svg"),
    ("mxgraph.aws4.checklist", None): _url_spec(f"{_RES}/AWSTrustedAdvisorChecklist.svg"),
    ("mxgraph.aws4.checklist_cost", None): _url_spec(f"{_RES}/AWSTrustedAdvisorChecklistCost.svg"),
    ("mxgraph.aws4.checklist_fault_tolerant", None): _url_spec(f"{_RES}/AWSTrustedAdvisorChecklistFaultTolerant.svg"),
    ("mxgraph.aws4.checklist_performance", None): _url_spec(f"{_RES}/AWSTrustedAdvisorChecklistPerformance.svg"),
    ("mxgraph.aws4.checklist_security", None): _url_spec(f"{_RES}/AWSTrustedAdvisorChecklistSecurity.svg"),
    ("mxgraph.aws4.systems_manager_opscenter", None): _url_spec(f"{_RES}/AWSSystemsManagerOpsCenter.svg"),
    # No official service icon; without this the tile would use the resource icon of the same name.
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.systems_manager_incident_manager"): _aws4_spec(
        "systems manager incident manager", "#E7157B", "#FFFFFF", 64.0, 64.0
    ),
    # -------------------------------------------------------------------------
    # AWS / Media Services
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.media_services"): _url_spec(f"{_CATEGORY}/MediaServices.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.deadline_cloud"): _url_spec(f"{_ARCH}/AWSDeadlineCloud.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.elemental"): _url_spec(f"{_ARCH}/AWSElementalAppliancesSoftware.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.elemental_mediaconnect"): _url_spec(f"{_ARCH}/AWSElementalMediaConnect.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.elemental_mediaconvert"): _url_spec(f"{_ARCH}/AWSElementalMediaConvert.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.elemental_medialive"): _url_spec(f"{_ARCH}/AWSElementalMediaLive.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.elemental_mediapackage"): _url_spec(f"{_ARCH}/AWSElementalMediaPackage.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.elemental_mediastore"): _url_spec(f"{_ARCH}/AWSElementalMediaStore.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.elemental_mediatailor"): _url_spec(f"{_ARCH}/AWSElementalMediaTailor.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.thinkbox_deadline"): _url_spec(f"{_ARCH}/AWSThinkboxDeadline.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.thinkbox_frost"): _url_spec(f"{_ARCH}/AWSThinkboxFrost.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.thinkbox_krakatoa"): _url_spec(f"{_ARCH}/AWSThinkboxKrakatoa.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.thinkbox_stoke"): _url_spec(f"{_ARCH}/AWSThinkboxStoke.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.thinkbox_xmesh"): _url_spec(f"{_ARCH}/AWSThinkboxXMesh.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.interactive_video"): _url_spec(f"{_ARCH}/AmazonInteractiveVideoService.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.elemental_link"): _url_spec(f"{_ARCH}/AWSElementalLink.svg"),
    ("mxgraph.aws4.cloud_digital_interface", None): _url_spec(f"{_RES}/AWSCloudDigitalInterface.svg"),
    ("mxgraph.aws4.mediaconnect_gateway", None): _url_spec(f"{_RES}/AWSElementalMediaConnectMediaConnectGateway.svg"),
    # -------------------------------------------------------------------------
    # AWS / Migration Modernization
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.migration_and_transfer"): _url_spec(f"{_CATEGORY}/MigrationModernization.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.application_discovery_service"): _url_spec(f"{_ARCH}/AWSApplicationDiscoveryService.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.datasync"): _url_spec(f"{_ARCH}/AWSDataSync.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.data_transfer_terminal"): _url_spec(f"{_ARCH}/AWSDataTransferTerminal.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.mainframe_modernization"): _url_spec(f"{_ARCH}/AWSMainframeModernization.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.migration_evaluator"): _url_spec(f"{_ARCH}/AWSMigrationEvaluator.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.snowball"): _url_spec(f"{_ARCH}/AWSSnowball.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.snowball_edge"): _url_spec(f"{_ARCH}/AWSSnowballEdge.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.cloudendure_migration"): _url_spec(f"{_ARCH}/AWSApplicationMigrationService.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.transfer_family"): _url_spec(f"{_ARCH}/AWSTransferFamily.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.transform"): _url_spec(f"{_ARCH}/AWSTransform.svg"),
    ("mxgraph.aws4.application_discovery_service_aws_agentless_collector", None): _url_spec(f"{_RES}/AWSApplicationDiscoveryServiceAWSAgentlessCollector.svg"),
    ("mxgraph.aws4.application_discovery_service_aws_discovery_agent", None): _url_spec(f"{_RES}/AWSApplicationDiscoveryServiceAWSDiscoveryAgent.svg"),
    ("mxgraph.aws4.application_discovery_service_migration_evaluator_collector", None): _url_spec(f"{_RES}/AWSApplicationDiscoveryServiceMigrationEvaluatorCollector.svg"),
    ("mxgraph.aws4.agent2", None): _url_spec(f"{_RES}/AWSDatasyncAgent.svg"),
    ("mxgraph.aws4.datasync_discovery", None): _url_spec(f"{_RES}/AWSDataSyncDiscovery.svg"),
    ("mxgraph.aws4.mainframe_modernization_analyzer", None): _url_spec(f"{_RES}/AWSMainframeModernizationAnalyzer.svg"),
    ("mxgraph.aws4.mainframe_modernization_compiler", None): _url_spec(f"{_RES}/AWSMainframeModernizationCompiler.svg"),
    ("mxgraph.aws4.mainframe_modernization_converter", None): _url_spec(f"{_RES}/AWSMainframeModernizationConverter.svg"),
    ("mxgraph.aws4.mainframe_modernization_developer", None): _url_spec(f"{_RES}/AWSMainframeModernizationDeveloper.svg"),
    ("mxgraph.aws4.mainframe_modernization_runtime", None): _url_spec(f"{_RES}/AWSMainframeModernizationRuntime.svg"),
    ("mxgraph.aws4.transfer_family_aws_as2", None): _url_spec(f"{_RES}/AWSTransferFamilyAWSAS2.svg"),
    ("mxgraph.aws4.transfer_for_ftp_resource", None): _url_spec(f"{_RES}/AWSTransferFamilyAWSFTP.svg"),
    ("mxgraph.aws4.transfer_for_ftps_resource", None): _url_spec(f"{_RES}/AWSTransferFamilyAWSFTPS.svg"),
    ("mxgraph.aws4.transfer_for_sftp_resource", None): _url_spec(f"{_RES}/AWSTransferFamilyAWSSFTP.svg"),
    # -------------------------------------------------------------------------
    # AWS / Network Content Delivery
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.networking_and_content_delivery"): _url_spec(f"{_CATEGORY}/NetworkingContentDelivery.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.application_recovery_controller"): _url_spec(f"{_ARCH}/AmazonApplicationRecoveryController.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.cloud_directory"): _url_spec(f"{_ARCH}/AmazonCloudDirectory.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.cloudfront"): _url_spec(f"{_ARCH}/AmazonCloudFront.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.route_53"): _url_spec(f"{_ARCH}/AmazonRoute53.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.vpc_privatelink"): _url_spec(f"{_ARCH}/AWSPrivateLink.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.vpc"): _url_spec(f"{_ARCH}/AmazonVirtualPrivateCloud.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.vpc_lattice"): _url_spec(f"{_ARCH}/AmazonVPCLattice.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.app_mesh"): _url_spec(f"{_ARCH}/AWSAppMesh.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.client_vpn"): _url_spec(f"{_ARCH}/AWSClientVPN.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.site_to_site_vpn"): _url_spec(f"{_ARCH}/AWSSitetoSiteVPN.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.cloud_map"): _url_spec(f"{_ARCH}/AWSCloudMap.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.cloud_wan"): _url_spec(f"{_ARCH}/AWSCloudWAN.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.direct_connect"): _url_spec(f"{_ARCH}/AWSDirectConnect.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.global_accelerator"): _url_spec(f"{_ARCH}/AWSGlobalAccelerator.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.rtb_fabric"): _url_spec(f"{_ARCH}/AWSRTBFabric.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.transit_gateway"): _url_spec(f"{_ARCH}/AWSTransitGateway.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.verified_access"): _url_spec(f"{_ARCH}/AWSVerifiedAccess.svg"),
    ("mxgraph.aws4.download_distribution", None): _url_spec(f"{_RES}/AmazonCloudFrontDownloadDistribution.svg"),
    ("mxgraph.aws4.cloudfront_functions", None): _url_spec(f"{_RES}/AmazonCloudFrontFunctions.svg"),
    ("mxgraph.aws4.edge_location", None): _url_spec(f"{_RES}/AmazonCloudFrontEdgeLocation.svg"),
    ("mxgraph.aws4.streaming_distribution", None): _url_spec(f"{_RES}/AmazonCloudFrontStreamingDistribution.svg"),
    ("mxgraph.aws4.route_53_readiness_checks", None): _url_spec(f"{_RES}/AmazonRoute53ReadinessChecks.svg"),
    ("mxgraph.aws4.hosted_zone", None): _url_spec(f"{_RES}/AmazonRoute53HostedZone.svg"),
    ("mxgraph.aws4.vpc_carrier_gateway", None): _url_spec(f"{_RES}/AmazonVPCCarrierGateway.svg"),
    ("mxgraph.aws4.route_53_resolver", None): _url_spec(f"{_RES}/AmazonRoute53Resolver.svg"),
    ("mxgraph.aws4.route_53_resolver_dns_firewall", None): _url_spec(f"{_RES}/AmazonRoute53ResolverDNSFirewall.svg"),
    ("mxgraph.aws4.route_53_resolver_query_logging", None): _url_spec(f"{_RES}/AmazonRoute53ResolverQueryLogging.svg"),
    ("mxgraph.aws4.route_table", None): _url_spec(f"{_RES}/AmazonRoute53RouteTable.svg"),
    ("mxgraph.aws4.route_53_routing_controls", None): _url_spec(f"{_RES}/AmazonRoute53RoutingControls.svg"),
    ("mxgraph.aws4.customer_gateway", None): _url_spec(f"{_RES}/AmazonVPCCustomerGateway.svg"),
    ("mxgraph.aws4.elastic_network_adapter", None): _url_spec(f"{_RES}/AmazonVPCElasticNetworkAdapter.svg"),
    ("mxgraph.aws4.elastic_network_interface", None): _url_spec(f"{_RES}/AmazonVPCElasticNetworkInterface.svg"),
    ("mxgraph.aws4.endpoints", None): _url_spec(f"{_RES}/AmazonVPCEndpoints.svg"),
    ("mxgraph.aws4.flow_logs", None): _url_spec(f"{_RES}/AmazonVPCFlowLogs.svg"),
    ("mxgraph.aws4.gateway", None): _url_spec(f"{_RES}/AWSDirectConnectGateway.svg"),
    ("mxgraph.aws4.transit_gateway_attachment", None): _url_spec(f"{_RES}/AWSTransitGatewayAttachment.svg"),
    ("mxgraph.aws4.internet_gateway", None): _url_spec(f"{_RES}/AmazonVPCInternetGateway.svg"),
    ("mxgraph.aws4.mesh", None): _url_spec(f"{_RES}/AWSAppMeshMesh.svg"),
    ("mxgraph.aws4.nat_gateway", None): _url_spec(f"{_RES}/AmazonVPCNATGateway.svg"),
    ("mxgraph.aws4.vpc_network_access_analyzer", None): _url_spec(f"{_RES}/AmazonVPCNetworkAccessAnalyzer.svg"),
    ("mxgraph.aws4.namespace", None): _url_spec(f"{_RES}/AWSCloudMapNamespace.svg"),
    ("mxgraph.aws4.network_access_control_list", None): _url_spec(f"{_RES}/AmazonVPCNetworkAccessControlList.svg"),
    ("mxgraph.aws4.peering", None): _url_spec(f"{_RES}/AmazonVPCPeeringConnection.svg"),
    ("mxgraph.aws4.vpc_reachability_analyzer", None): _url_spec(f"{_RES}/AmazonVPCReachabilityAnalyzer.svg"),
    ("mxgraph.aws4.resource", None): _url_spec(f"{_RES}/AWSCloudMapResource.svg"),
    ("mxgraph.aws4.cloud_wan_segment_network", None): _url_spec(f"{_RES}/AWSCloudWANSegmentNetwork.svg"),
    ("mxgraph.aws4.cloud_wan_core_network_edge", None): _url_spec(f"{_RES}/AWSCloudWANCoreNetworkEdge.svg"),
    ("mxgraph.aws4.cloud_wan_transit_gateway_route_table_attachment", None): _url_spec(f"{_RES}/AWSCloudWANTransitGatewayRouteTableAttachment.svg"),
    ("mxgraph.aws4.cloud_wan_virtual_pop", None): _url_spec(f"{_RES}/AWSCloudWANCoreNetworkEdge.svg"),
    ("mxgraph.aws4.service", None): _url_spec(f"{_RES}/AWSCloudMapService.svg"),
    ("mxgraph.aws4.application_load_balancer", None): _url_spec(f"{_RES}/ElasticLoadBalancingApplicationLoadBalancer.svg"),
    ("mxgraph.aws4.classic_load_balancer", None): _url_spec(f"{_RES}/ElasticLoadBalancingClassicLoadBalancer.svg"),
    ("mxgraph.aws4.gateway_load_balancer", None): _url_spec(f"{_RES}/ElasticLoadBalancingGatewayLoadBalancer.svg"),
    ("mxgraph.aws4.router", None): _url_spec(f"{_RES}/AmazonVPCRouter.svg"),
    ("mxgraph.aws4.virtual_gateway", None): _url_spec(f"{_RES}/AWSAppMeshVirtualGateway.svg"),
    ("mxgraph.aws4.virtual_node", None): _url_spec(f"{_RES}/AWSAppMeshVirtualNode.svg"),
    ("mxgraph.aws4.virtual_router", None): _url_spec(f"{_RES}/AWSAppMeshVirtualRouter.svg"),
    ("mxgraph.aws4.virtual_service", None): _url_spec(f"{_RES}/AWSAppMeshVirtualService.svg"),
    ("mxgraph.aws4.vpn_connection", None): _url_spec(f"{_RES}/AmazonVPCVPNConnection.svg"),
    ("mxgraph.aws4.vpn_gateway", None): _url_spec(f"{_RES}/AmazonVPCVPNGateway.svg"),
    ("mxgraph.aws4.vpc_traffic_mirroring", None): _url_spec(f"{_RES}/AmazonVPCTrafficMirroring.svg"),
    ("mxgraph.aws4.vpc_virtual_private_cloud_vpc", None): _url_spec(f"{_RES}/AmazonVPCVirtualprivatecloudVPC.svg"),
    ("mxgraph.aws4.network_load_balancer", None): _url_spec(f"{_RES}/ElasticLoadBalancingNetworkLoadBalancer.svg"),
    # -------------------------------------------------------------------------
    # AWS / Quantum Technologies
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.quantum_technologies"): _url_spec(f"{_CATEGORY}/QuantumTechnologies.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.braket"): _url_spec(f"{_ARCH}/AmazonBraket.svg"),
    ("mxgraph.aws4.braket_chandelier", None): _url_spec(f"{_RES}/AmazonBraketChandelier.svg"),
    ("mxgraph.aws4.braket_chip", None): _url_spec(f"{_RES}/AmazonBraketChip.svg"),
    ("mxgraph.aws4.braket_embedded_simulator", None): _url_spec(f"{_RES}/AmazonBraketEmbeddedSimulator.svg"),
    ("mxgraph.aws4.braket_managed_simulator", None): _url_spec(f"{_RES}/AmazonBraketManagedSimulator.svg"),
    ("mxgraph.aws4.braket_noise_simulator", None): _url_spec(f"{_RES}/AmazonBraketNoiseSimulator.svg"),
    ("mxgraph.aws4.braket_qpu", None): _url_spec(f"{_RES}/AmazonBraketQPU.svg"),
    ("mxgraph.aws4.braket_simulator", None): _url_spec(f"{_RES}/AmazonBraketSimulator.svg"),
    ("mxgraph.aws4.braket_simulator_1", None): _url_spec(f"{_RES}/AmazonBraketSimulator1.svg"),
    ("mxgraph.aws4.braket_simulator_2", None): _url_spec(f"{_RES}/AmazonBraketSimulator2.svg"),
    ("mxgraph.aws4.braket_simulator_3", None): _url_spec(f"{_RES}/AmazonBraketSimulator3.svg"),
    ("mxgraph.aws4.braket_simulator_4", None): _url_spec(f"{_RES}/AmazonBraketSimulator4.svg"),
    ("mxgraph.aws4.braket_state_vector", None): _url_spec(f"{_RES}/AmazonBraketStateVector.svg"),
    ("mxgraph.aws4.braket_tensor_network", None): _url_spec(f"{_RES}/AmazonBraketTensorNetwork.svg"),
    # -------------------------------------------------------------------------
    # AWS / Satellite
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.satellite"): _url_spec(f"{_CATEGORY}/Satellite.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.ground_station"): _url_spec(f"{_ARCH}/AWSGroundStation.svg"),
    # -------------------------------------------------------------------------
    # AWS / Security Identity Compliance
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.security_identity_and_compliance"): _url_spec(f"{_CATEGORY}/SecurityIdentity.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.cognito"): _url_spec(f"{_ARCH}/AmazonCognito.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.detective"): _url_spec(f"{_ARCH}/AmazonDetective.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.inspector"): _url_spec(f"{_ARCH}/AmazonInspector.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.macie"): _url_spec(f"{_ARCH}/AmazonMacie.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.security_lake"): _url_spec(f"{_ARCH}/AmazonSecurityLake.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.verified_permissions"): _url_spec(f"{_ARCH}/AmazonVerifiedPermissions.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.artifact"): _url_spec(f"{_ARCH}/AWSArtifact.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.audit_manager"): _url_spec(f"{_ARCH}/AWSAuditManager.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.certificate_manager_3"): _url_spec(f"{_ARCH}/AWSCertificateManager.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.cloudhsm"): _url_spec(f"{_ARCH}/AWSCloudHSM.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.directory_service"): _url_spec(f"{_ARCH}/AWSDirectoryService.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.firewall_manager"): _url_spec(f"{_ARCH}/AWSFirewallManager.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.identity_and_access_management"): _url_spec(f"{_ARCH}/AWSIdentityandAccessManagement.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.key_management_service"): _url_spec(f"{_ARCH}/AWSKeyManagementService.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.network_firewall"): _url_spec(f"{_ARCH}/AWSNetworkFirewall.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.payment_cryptography"): _url_spec(f"{_ARCH}/AWSPaymentCryptography.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.private_certificate_authority"): _url_spec(f"{_ARCH}/AWSPrivateCertificateAuthority.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.resource_access_manager"): _url_spec(f"{_ARCH}/AWSResourceAccessManager.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.secrets_manager"): _url_spec(f"{_ARCH}/AWSSecretsManager.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.security_agent"): _url_spec(f"{_ARCH}/AWSSecurityAgent.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.security_hub"): _url_spec(f"{_ARCH}/AWSSecurityHub.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.security_incident_response"): _url_spec(f"{_ARCH}/AWSSecurityIncidentResponse.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.shield"): _url_spec(f"{_ARCH}/AWSShield.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.signer"): _url_spec(f"{_ARCH}/AWSSigner.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.single_sign_on"): _url_spec(f"{_ARCH}/AWSIAMIdentityCenter.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.waf"): _url_spec(f"{_ARCH}/AWSWAF.svg"),
    ("mxgraph.aws4.access_analyzer", None): _url_spec(f"{_RES}/AWSIdentityAccessManagementIAMAccessAnalyzer.svg"),
    ("mxgraph.aws4.identity_access_management_iam_roles_anywhere", None): _url_spec(f"{_RES}/AWSIdentityAccessManagementIAMRolesAnywhere.svg"),
    ("mxgraph.aws4.ad_connector", None): _url_spec(f"{_RES}/AWSDirectoryServiceADConnector.svg"),
    ("mxgraph.aws4.aws_managed_microsoft_ad", None): _url_spec(f"{_RES}/AWSDirectoryServiceAWSManagedMicrosoftAD.svg"),
    ("mxgraph.aws4.agent", None): _url_spec(f"{_RES}/AmazonInspectorAgent.svg"),
    ("mxgraph.aws4.certificate_manager_2", None): _url_spec(f"{_RES}/AWSCertificateManagerCertificateAuthority.svg"),
    ("mxgraph.aws4.addon", None): _url_spec(f"{_RES}/AWSIdentityAccessManagementAddon.svg"),
    ("mxgraph.aws4.sts", None): _url_spec(f"{_RES}/AWSIdentityAccessManagementAWSSTS.svg"),
    ("mxgraph.aws4.sts_alternate", None): _url_spec(f"{_RES}/AWSIdentityAccessManagementAWSSTSAlternate.svg"),
    ("mxgraph.aws4.data_encryption_key", None): _url_spec(f"{_RES}/AWSIdentityAccessManagementDataEncryptionKey.svg"),
    ("mxgraph.aws4.encrypted_data", None): _url_spec(f"{_RES}/AWSIdentityAccessManagementEncryptedData.svg"),
    ("mxgraph.aws4.long_term_security_credential", None): _url_spec(f"{_RES}/AWSIdentityAccessManagementLongTermSecurityCredential.svg"),
    ("mxgraph.aws4.mfa_token", None): _url_spec(f"{_RES}/AWSIdentityAccessManagementMFAToken.svg"),
    ("mxgraph.aws4.permissions", None): _url_spec(f"{_RES}/AWSIdentityAccessManagementPermissions.svg"),
    ("mxgraph.aws4.temporary_security_credential", None): _url_spec(f"{_RES}/AWSIdentityAccessManagementTemporarySecurityCredential.svg"),
    ("mxgraph.aws4.key_management_service_external_key_store", None): _url_spec(f"{_RES}/AWSKeyManagementServiceExternalKeyStore.svg"),
    ("mxgraph.aws4.network_firewall_endpoints", None): _url_spec(f"{_RES}/AWSNetworkFirewallEndpoints.svg"),
    ("mxgraph.aws4.managed_ms_ad", None): _url_spec(f"{_RES}/AWSDirectoryServiceAWSManagedMicrosoftAD.svg"),
    ("mxgraph.aws4.finding", None): _url_spec(f"{_RES}/AWSSecurityHubFinding.svg"),
    ("mxgraph.aws4.waf_bad_bot", None): _url_spec(f"{_RES}/AWSWAFBadBot.svg"),
    ("mxgraph.aws4.waf_bot", None): _url_spec(f"{_RES}/AWSWAFBot.svg"),
    ("mxgraph.aws4.waf_bot_control", None): _url_spec(f"{_RES}/AWSWAFBotControl.svg"),
    ("mxgraph.aws4.waf_labels", None): _url_spec(f"{_RES}/AWSWAFLabels.svg"),
    ("mxgraph.aws4.waf_managed_rule", None): _url_spec(f"{_RES}/AWSWAFManagedRule.svg"),
    ("mxgraph.aws4.waf_rule", None): _url_spec(f"{_RES}/AWSWAFRule.svg"),
    ("mxgraph.aws4.filtering_rule", None): _url_spec(f"{_RES}/AWSWAFFilteringRule.svg"),
    ("mxgraph.aws4.simple_ad", None): _url_spec(f"{_RES}/AWSDirectoryServiceSimpleAD.svg"),
    # -------------------------------------------------------------------------
    # AWS / Serverless
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.serverless"): _url_spec(f"{_CATEGORY}/Serverless.svg", cover_scale=1.3),
    # -------------------------------------------------------------------------
    # AWS / Storage
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.storage"): _url_spec(f"{_CATEGORY}/Storage.svg", cover_scale=1.3),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.elastic_block_store"): _url_spec(f"{_ARCH}/AmazonElasticBlockStore.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.file_cache"): _url_spec(f"{_ARCH}/AmazonFileCache.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.elastic_file_system"): _url_spec(f"{_ARCH}/AmazonEFS.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.fsx"): _url_spec(f"{_ARCH}/AmazonFSx.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.fsx_for_lustre"): _url_spec(f"{_ARCH}/AmazonFSxforLustre.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.fsx_for_netapp_ontap"): _url_spec(f"{_ARCH}/AmazonFSxforNetAppONTAP.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.fsx_for_openzfs"): _url_spec(f"{_ARCH}/AmazonFSxforOpenZFS.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.fsx_for_windows_file_server"): _url_spec(f"{_ARCH}/AmazonFSxforWFS.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.s3_on_outposts_storage"): _url_spec(f"{_ARCH}/AmazonS3onOutposts.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.glacier"): _url_spec(f"{_ARCH}/AmazonSimpleStorageServiceGlacier.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.s3"): _url_spec(f"{_ARCH}/AmazonSimpleStorageService.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.backup"): _url_spec(f"{_ARCH}/AWSBackup.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.storage_gateway"): _url_spec(f"{_ARCH}/AWSStorageGateway.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.cloudendure_disaster_recovery"): _url_spec(f"{_ARCH}/AWSElasticDisasterRecovery.svg"),
    ("mxgraph.aws4.elastic_block_store_amazon_data_lifecycle_manager", None): _url_spec(f"{_RES}/AmazonElasticBlockStoreAmazonDataLifecycleManager.svg"),
    ("mxgraph.aws4.snapshot", None): _url_spec(f"{_RES}/AmazonElasticBlockStoreSnapshot.svg"),
    ("mxgraph.aws4.volume", None): _url_spec(f"{_RES}/AmazonElasticBlockStoreVolume.svg"),
    ("mxgraph.aws4.elastic_block_store_volume_gp3", None): _url_spec(f"{_RES}/AmazonElasticBlockStoreVolumegp3.svg"),
    ("mxgraph.aws4.elastic_file_system_elastic_throughput", None): _url_spec(f"{_RES}/AmazonElasticFileSystemElasticThroughput.svg"),
    ("mxgraph.aws4.file_gateway", None): _url_spec(f"{_RES}/AWSStorageGatewayFileGateway.svg"),
    ("mxgraph.aws4.fsx_file_gateway", None): _url_spec(f"{_RES}/AWSStorageGatewayAmazonFSxFileGateway.svg"),
    ("mxgraph.aws4.s3_file_gateway", None): _url_spec(f"{_RES}/AWSStorageGatewayAmazonS3FileGateway.svg"),
    ("mxgraph.aws4.file_system", None): _url_spec(f"{_RES}/AmazonElasticFileSystemFileSystem.svg"),
    ("mxgraph.aws4.elastic_file_system_intelligent_tiering", None): _url_spec(f"{_RES}/AmazonElasticFileSystemEFSIntelligentTiering.svg"),
    ("mxgraph.aws4.elastic_file_system_one_zone", None): _url_spec(f"{_RES}/AmazonElasticFileSystemEFSOneZone.svg"),
    ("mxgraph.aws4.elastic_file_system_infrequent_access", None): _url_spec(f"{_RES}/AmazonElasticFileSystemEFSStandardInfrequentAccess.svg"),
    ("mxgraph.aws4.elastic_file_system_one_zone_infrequent_access", None): _url_spec(f"{_RES}/AmazonElasticFileSystemEFSOneZoneInfrequentAccess.svg"),
    ("mxgraph.aws4.elastic_file_system_standard", None): _url_spec(f"{_RES}/AmazonElasticFileSystemEFSStandard.svg"),
    ("mxgraph.aws4.file_cache_hybrid_nfs_linked_datasets", None): _url_spec(f"{_RES}/AmazonFileCacheHybridNFSlinkeddatasets.svg"),
    ("mxgraph.aws4.file_cache_on_premises_nfs_linked_datasets", None): _url_spec(f"{_RES}/AmazonFileCacheOnpremisesNFSlinkeddatasets.svg"),
    ("mxgraph.aws4.file_cache_s3_linked_datasets", None): _url_spec(f"{_RES}/AmazonFileCacheS3linkeddatasets.svg"),
    ("mxgraph.aws4.general_access_points", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceGeneralAccessPoints.svg"),
    ("mxgraph.aws4.archive", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceGlacierVault.svg"),
    ("mxgraph.aws4.backup_audit_manager", None): _url_spec(f"{_RES}/AWSBackupAuditManager.svg"),
    ("mxgraph.aws4.aws_backup_for_aws_cloudformation", None): _url_spec(f"{_RES}/AWSBackupAWSBackupforAWSCloudFormation.svg"),
    ("mxgraph.aws4.aws_backup_support_for_amazon_fsx_for_netapp_ontap", None): _url_spec(f"{_RES}/AWSBackupAWSBackupsupportforAmazonFSxforNetAppONTAP.svg"),
    ("mxgraph.aws4.backup_aws_backup_support_for_amazon_s3", None): _url_spec(f"{_RES}/AWSBackupAWSBackupsupportforAmazonS3.svg"),
    ("mxgraph.aws4.backup_aws_backup_support_for_vmware_workloads", None): _url_spec(f"{_RES}/AWSBackupAWSBackupSupportforVMwareWorkloads.svg"),
    ("mxgraph.aws4.backup_plan", None): _url_spec(f"{_RES}/AWSBackupBackupPlan.svg"),
    ("mxgraph.aws4.backup_restore", None): _url_spec(f"{_RES}/AWSBackupBackupRestore.svg"),
    ("mxgraph.aws4.backup_vault", None): _url_spec(f"{_RES}/AWSBackupBackupVault.svg"),
    ("mxgraph.aws4.backup_compliance_reporting", None): _url_spec(f"{_RES}/AWSBackupComplianceReporting.svg"),
    ("mxgraph.aws4.backup_compute", None): _url_spec(f"{_RES}/AWSBackupCompute.svg"),
    ("mxgraph.aws4.backup_database", None): _url_spec(f"{_RES}/AWSBackupDatabase.svg"),
    ("mxgraph.aws4.backup_gateway", None): _url_spec(f"{_RES}/AWSBackupGateway.svg"),
    ("mxgraph.aws4.aws_backup_legal_hold", None): _url_spec(f"{_RES}/AWSBackupLegalHold.svg"),
    ("mxgraph.aws4.backup_recovery_point_objective", None): _url_spec(f"{_RES}/AWSBackupRecoveryPointObjective.svg"),
    ("mxgraph.aws4.backup_recovery_time_objective", None): _url_spec(f"{_RES}/AWSBackupRecoveryTimeObjective.svg"),
    ("mxgraph.aws4.backup_storage", None): _url_spec(f"{_RES}/AWSBackupStorage.svg"),
    ("mxgraph.aws4.aws_backup_vault_lock", None): _url_spec(f"{_RES}/AWSBackupVaultLock.svg"),
    ("mxgraph.aws4.backup_virtual_machine", None): _url_spec(f"{_RES}/AWSBackupVirtualMachine.svg"),
    ("mxgraph.aws4.backup_virtual_machine_monitor", None): _url_spec(f"{_RES}/AWSBackupVirtualMachineMonitor.svg"),
    ("mxgraph.aws4.vault", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceGlacierArchive.svg"),
    ("mxgraph.aws4.bucket", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceBucket.svg"),
    ("mxgraph.aws4.intelligent_tiering", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3IntelligentTiering.svg"),
    ("mxgraph.aws4.s3_multi_region_access_points", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3MultiRegionAccessPoints.svg"),
    ("mxgraph.aws4.s3_object_lambda", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3ObjectLambda.svg"),
    ("mxgraph.aws4.s3_object_lambda_access_points", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3ObjectLambdaAccessPoints.svg"),
    ("mxgraph.aws4.s3_object_lock", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3ObjectLock.svg"),
    ("mxgraph.aws4.s3_on_outposts", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3OnOutposts.svg"),
    ("mxgraph.aws4.standard_ia", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3StandardIA.svg"),
    ("mxgraph.aws4.s3_storage_lens", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3StorageLens.svg"),
    ("mxgraph.aws4.s3_tables", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3Tables.svg"),
    ("mxgraph.aws4.s3_vectors", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3Vectors.svg"),
    ("mxgraph.aws4.one_zone_ia", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3OneZoneIA.svg"),
    ("mxgraph.aws4.glacier", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3GlacierFlexibleRetrieval.svg"),
    ("mxgraph.aws4.simple_storage_service_s3_glacier_instant_retrieval", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3GlacierInstantRetrieval.svg"),
    ("mxgraph.aws4.glacier_deep_archive", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3GlacierDeepArchive.svg"),
    ("mxgraph.aws4.simple_storage_service_directory_bucket", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceDirectorybucket.svg"),
    ("mxgraph.aws4.replication", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3Replication.svg"),
    ("mxgraph.aws4.replication_time_control", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3ReplicationTimeControl.svg"),
    ("mxgraph.aws4.s3_select", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3Select.svg"),
    ("mxgraph.aws4.object", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceObject.svg"),
    ("mxgraph.aws4.s3_batch_operations", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3BatchOperations.svg"),
    ("mxgraph.aws4.s3_express_one_zone", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3ExpressOneZone.svg"),
    ("mxgraph.aws4.import_export", None): _url_spec(f"{_RES}/AWSSnowballSnowballImportExport.svg"),
    ("mxgraph.aws4.tape_gateway", None): _url_spec(f"{_RES}/AWSStorageGatewayTapeGateway.svg"),
    ("mxgraph.aws4.volume_gateway", None): _url_spec(f"{_RES}/AWSStorageGatewayVolumeGateway.svg"),
    ("mxgraph.aws4.cached_volume", None): _url_spec(f"{_RES}/AWSStorageGatewayCachedVolume.svg"),
    ("mxgraph.aws4.non_cached_volume", None): _url_spec(f"{_RES}/AWSStorageGatewayNoncachedVolume.svg"),
    ("mxgraph.aws4.virtual_tape_library", None): _url_spec(f"{_RES}/AWSStorageGatewayVirtualTapeLibrary.svg"),
    ("mxgraph.aws4.multiple_volumes_resource", None): _url_spec(f"{_RES}/AmazonElasticBlockStoreMultipleVolumes.svg"),
    ("mxgraph.aws4.vpc_access_points", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceVPCAccessPoints.svg"),
    # -------------------------------------------------------------------------
    # Older draw.io shape names (no longer in the palette)
    # -------------------------------------------------------------------------
    ("mxgraph.aws4.alexa_enabled_device", None): _url_spec(f"{_RES}/AWSIoTAlexaVoiceService.svg"),
    ("mxgraph.aws4.alexa_voice_service", None): _url_spec(f"{_RES}/AWSIoTAlexaEnabledDevice.svg"),
    ("mxgraph.aws4.aws_backup_virtual_machine_monitor", None): _url_spec(f"{_RES}/AWSBackupVirtualMachineMonitor.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.aws_user_notifications"): _url_spec(f"{_ARCH}/AWSUserNotifications.svg"),
    ("mxgraph.aws4.backup_backup_plan", None): _url_spec(f"{_RES}/AWSBackupBackupPlan.svg"),
    ("mxgraph.aws4.backup_backup_restore", None): _url_spec(f"{_RES}/AWSBackupBackupRestore.svg"),
    ("mxgraph.aws4.bycicle", None): _url_spec(f"{_RES}/AWSIoTThingBicycle.svg"),
    ("mxgraph.aws4.cloud_map_resource", None): _url_spec(f"{_RES}/AWSCloudMapResource.svg"),
    ("mxgraph.aws4.elastic_file_system_one_zone_standard", None): _url_spec(f"{_RES}/AmazonElasticFileSystemEFSStandard.svg"),
    ("mxgraph.aws4.elastic_file_system_standard_infrequent_access", None): _url_spec(f"{_RES}/AmazonElasticFileSystemEFSStandardInfrequentAccess.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.elastic_inference"): _url_spec(f"{_ARCH}/AmazonElasticInference.svg"),
    ("mxgraph.aws4.infrequent_access_storage_class", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3StandardIA.svg"),
    ("mxgraph.aws4.instance_with_cloudwatch", None): _url_spec(f"{_RES}/AmazonEC2InstancewithCloudWatch.svg"),
    ("mxgraph.aws4.iot_device_defender_iot_device_jobs", None): _url_spec(f"{_RES}/AWSIoTDeviceDefenderIoTDeviceJobs.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.migration_hub"): _url_spec(f"{_ARCH}/AWSMigrationHub.svg"),
    ("mxgraph.aws4.migration_hub_refactor_spaces_applications", None): _url_spec(f"{_RES}/AWSMigrationHubRefactorSpacesApplications.svg"),
    ("mxgraph.aws4.migration_hub_refactor_spaces_environments", None): _url_spec(f"{_RES}/AWSMigrationHubRefactorSpacesEnvironments.svg"),
    ("mxgraph.aws4.migration_hub_refactor_spaces_services", None): _url_spec(f"{_RES}/AWSMigrationHubRefactorSpacesServices.svg"),
    ("mxgraph.aws4.mysql_db_instance_alternate", None): _url_spec(f"{_RES}/AmazonAuroraMySQLInstanceAlternate.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.open_3d_engine"): _url_spec(f"{_ARCH}/Open3DEngine.svg"),
    ("mxgraph.aws4.postgresql_instance", None): _url_spec(f"{_RES}/AmazonAuroraPostgreSQLInstanceAlternate.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.privatelink"): _url_spec(f"{_ARCH}/AWSPrivateLink.svg"),
    ("mxgraph.aws4.s3_replication_time_control", None): _url_spec(f"{_RES}/AmazonSimpleStorageServiceS3ReplicationTimeControl.svg"),
    ("mxgraph.aws4.saas_event_bus_resource", None): _url_spec(f"{_RES}/AmazonEventBridgeSaasPartnerEvent.svg"),
    ("mxgraph.aws4.security_hub_finding", None): _url_spec(f"{_RES}/AWSSecurityHubFinding.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.well_architected_tool"): _url_spec(f"{_ARCH}/AWSWellArchitectedTool.svg"),
    ("mxgraph.aws4.resourceicon", "mxgraph.aws4.workspaces_family_amazon_workspaces"): _url_spec(f"{_ARCH}/AmazonWorkSpaces.svg"),
}


def _normalize_drawio_aws_value(value: Optional[str]) -> Optional[str]:
    if not value:
        return None
    norm = value.strip().lower()
    return norm or None

# Group shapes use a small overlay table (grIcon), not the main icon map.
_AWS4_GROUP_CONFIG: Dict[str, object] = {
    "shape_types": {"mxgraph.aws4.group", "mxgraph.aws4.groupcenter"},
    "icons": {
    # AWS group/container icon overlays (draw.io style key: grIcon=mxgraph.aws4.group_*)
    # mxgraph.aws4.group_aws_cloud_alt is the "AWS" text variant in draw.io.
    "mxgraph.aws4.group_aws_cloud_alt": _group_icon_spec(f"{_GROUP}/AWSCloudlogo.svg"),
    "mxgraph.aws4.group_aws_cloud": _group_icon_spec(f"{_GROUP}/AWSCloud.svg"),
    "mxgraph.aws4.group_region": _group_icon_spec(f"{_GROUP}/Region.svg"),
    "mxgraph.aws4.group_auto_scaling_group": _group_icon_spec(
        f"{_GROUP}/AutoScalinggroup.svg",
        padding_color_mode="icon",
    ),
    "mxgraph.aws4.group_vpc2": _group_icon_spec(f"{_GROUP}/VirtualprivatecloudVPC.svg"),
    # draw.io uses group_security_group for both public/private subnets.
    # Listed in priority order; last entry is the unconditional default.
    "mxgraph.aws4.group_security_group": [
        _group_icon_spec(f"{_GROUP}/Publicsubnet.svg", match_label="public", match_fill="#f2f6e8"),
        _group_icon_spec(f"{_GROUP}/Privatesubnet.svg"),  # default
    ],
    "mxgraph.aws4.group_on_premise": _group_icon_spec(f"{_GROUP}/Servercontents.svg"),
    "mxgraph.aws4.group_corporate_data_center": _group_icon_spec(f"{_GROUP}/Corporatedatacenter.svg"),
    "mxgraph.aws4.group_elastic_beanstalk": _group_icon_spec(
        f"{_ARCH}/AWSElasticBeanstalk.svg",
        padding_color_mode="icon",
    ),
    "mxgraph.aws4.group_ec2_instance_contents": _group_icon_spec(
        f"{_GROUP}/EC2instancecontents.svg",
        padding_color_mode="icon",
    ),
    "mxgraph.aws4.group_spot_fleet": _group_icon_spec(
        f"{_GROUP}/SpotFleet.svg",
        padding_color_mode="icon",
    ),
    "mxgraph.aws4.group_aws_step_functions_workflow": _group_icon_spec(
        f"{_ARCH}/AWSStepFunctions.svg",
        padding_color_mode="icon",
    ),
    "mxgraph.aws4.group_account": _group_icon_spec(
        f"{_GROUP}/AWSAccount.svg",
        padding_color_mode="icon",
    ),
    "mxgraph.aws4.group_iot_greengrass_deployment": _group_icon_spec(f"{_GROUP}/AWSIoTGreengrassDeployment.svg"),
    "mxgraph.aws4.group_iot_greengrass": _group_icon_spec(f"{_ARCH}/AWSIoTGreengrass.svg"),
    },
}

_AWS4_GROUP_SHAPE_TYPES = cast(Set[str], _AWS4_GROUP_CONFIG["shape_types"])
_AWS4_GROUP_ICONS = cast(Dict[str, object], _AWS4_GROUP_CONFIG["icons"])


def _spec_cover_scale(spec: tuple) -> Optional[float]:
    if len(spec) < 3:
        return None
    meta = spec[-1] if isinstance(spec[-1], dict) else None
    if not meta:
        return None
    value = meta.get("cover_scale")
    if value is None:
        return None
    try:
        scale = float(value)
    except Exception:
        return None
    return scale if scale > 1.0 else None


def _image_data_from_aws4xml_spec(
    spec: tuple,
    style_str: Optional[str],
    *,
    is_resource_icon_shape: bool,
):
    """
    Turn an _aws4_spec(...) tuple into ImageData: style overrides, then rasterize via aws4.xml.
    Used for dict entries and for dynamic fallbacks that synthesize the same tuple shape.
    """
    from ..model.intermediate import ImageData

    if not spec or spec[0] != "aws4xml":
        return None
    cover_scale = _spec_cover_scale(spec)
    shape_name = spec[1]
    bg_hex = spec[2]
    fg_hex = spec[3]
    canvas_w = spec[4]
    canvas_h = spec[5]
    effective_bg_hex = bg_hex
    effective_bg_gradient_hex = None
    effective_gradient_direction = None
    effective_fg_hex = fg_hex
    if is_resource_icon_shape:
        style_fill = _get_style_value(style_str, "fillColor")
        if style_fill and style_fill.lower() != "none":
            effective_bg_hex = style_fill
        style_gradient = _get_style_value(style_str, "gradientColor")
        if style_gradient and style_gradient.lower() != "none":
            effective_bg_gradient_hex = style_gradient
            effective_gradient_direction = _get_style_value(style_str, "gradientDirection")
        # resourceIcon tiles: colored background + white glyph (non-illustration).
        if not shape_name.startswith("illustration "):
            effective_fg_hex = "#FFFFFF"
    if shape_name.startswith("illustration "):
        style_fill = _get_style_value(style_str, "fillColor")
        if style_fill and style_fill.lower() != "none":
            effective_fg_hex = style_fill
    data_uri = _build_shape_data_uri_from_aws4(
        shape_name=shape_name,
        background_hex=effective_bg_hex,
        background_gradient_hex=effective_bg_gradient_hex,
        gradient_direction=effective_gradient_direction,
        foreground_hex=effective_fg_hex,
        canvas_w=canvas_w,
        canvas_h=canvas_h,
    )
    if not data_uri:
        return None
    return ImageData(data_uri=data_uri, cover_scale=cover_scale)


def _image_data_from_ref(ref: str, *, cover_scale: Optional[float] = None):
    """Build ImageData from URL/data URI."""
    from ..model.intermediate import ImageData

    if ref.startswith("data:image/"):
        return ImageData(data_uri=ref, cover_scale=cover_scale)
    return ImageData(file_path=ref, cover_scale=cover_scale)


def resolve_aws_group_metadata(
    shape_type: Optional[str],
    style_str: Optional[str] = None,
    label_text: Optional[str] = None,
):
    """
    Resolve AWS group/container metadata in one pass.

    Returns dict:
      - apply_text_padding: bool
      - group_icon_key: Optional[str]
      - group_icon_image_data: Optional[ImageData]
      - group_icon_padding_ratio: Optional[float]
      - group_icon_padding_color_mode: Optional[str] ("stroke"|"icon")
    """
    shape_type_lower = (shape_type or "").strip().lower()
    vertical_align = (_get_style_value(style_str, "verticalAlign") or "").strip().lower()
    apply_text_padding = (shape_type_lower in _AWS4_GROUP_SHAPE_TYPES) or (vertical_align == "top")

    group_key = None
    icon_cfg = None
    if shape_type_lower in _AWS4_GROUP_SHAPE_TYPES:
        group_key = _normalize_drawio_aws_value(_get_style_value(style_str, "grIcon"))
        if group_key:
            entry = _AWS4_GROUP_ICONS.get(group_key)
            # Compatibility: accept short form "group_*" and expand to full draw.io key.
            if entry is None and "." not in group_key:
                entry = _AWS4_GROUP_ICONS.get(f"mxgraph.aws4.{group_key}")
            if isinstance(entry, list):
                label = (label_text or "").lower()
                fill = (_get_style_value(style_str, "fillColor") or "").lower()
                icon_cfg = next(
                    (e for e in entry if
                        not (e.get("match_label") or e.get("match_fill"))
                        or (e.get("match_label") and e["match_label"] in label)
                        or (e.get("match_fill") and e["match_fill"] == fill)
                    ),
                    entry[-1],
                )
            else:
                icon_cfg = entry

    icon_data = None
    padding_ratio = None
    padding_color_mode = None
    if icon_cfg:
        ref = icon_cfg["spec"][1]
        cover_scale = icon_cfg.get("cover_scale")
        icon_data = _image_data_from_ref(
            ref,
            cover_scale=float(cover_scale) if cover_scale is not None else None,
        )
        pr = icon_cfg.get("padding_ratio")
        padding_ratio = float(pr) if pr is not None else None
        padding_color_mode = str(icon_cfg.get("padding_color_mode", "stroke"))

    return {
        "apply_text_padding": bool(apply_text_padding),
        "group_icon_key": group_key,
        "group_icon_image_data": icon_data,
        "group_icon_padding_ratio": padding_ratio,
        "group_icon_padding_color_mode": padding_color_mode,
    }


def _drawio_lookup_keys(shape_type: str, res_icon: Optional[str]) -> List[tuple[str, Optional[str]]]:
    """
    Build draw.io-native lookup keys ordered by priority.

    Primary:
      - direct shape key: (shape, None)
      - resourceIcon key: (shape=...resourceIcon, resIcon=...)
    Compatibility fallback:
      - resIcon as direct shape
      - amazon_* alias shapes
    """
    shape_type_norm = _normalize_drawio_aws_value(shape_type)
    res_icon_norm = _normalize_drawio_aws_value(res_icon)
    if not shape_type_norm or not is_aws_shape_type(shape_type_norm):
        return []

    keys: List[tuple[str, Optional[str]]] = []
    is_resource_icon_shape = "resourceicon" in shape_type_norm

    if is_resource_icon_shape and res_icon_norm:
        keys.append((shape_type_norm, res_icon_norm))
    else:
        keys.append((shape_type_norm, None))

    # Fallback: if resIcon exists, try the resIcon shape directly.
    if res_icon_norm:
        keys.append((res_icon_norm, None))
        icon_suffix = res_icon_norm.split(".")[-1] if "." in res_icon_norm else res_icon_norm
        if icon_suffix:
            keys.append((f"mxgraph.aws4.amazon_{icon_suffix}", None))

    # Fallback: try amazon_<shape_suffix> for legacy compatibility.
    shape_suffix = shape_type_norm.split(".")[-1] if "." in shape_type_norm else shape_type_norm
    if shape_suffix:
        keys.append((f"mxgraph.aws4.amazon_{shape_suffix}", None))

    # Keep order while removing duplicates.
    deduped: List[tuple[str, Optional[str]]] = []
    seen = set()
    for k in keys:
        if k in seen:
            continue
        seen.add(k)
        deduped.append(k)
    return deduped


def _get_style_value(style_str: Optional[str], key: str) -> Optional[str]:
    """Extract a single style value from draw.io style string."""
    if not style_str:
        return None
    for part in style_str.split(";"):
        if "=" in part:
            k, v = part.split("=", 1)
            if k.strip() == key:
                value = v.strip()
                return value or None
    return None


def get_aws_icon_data_uri(
    shape_type: str,
    style_str: Optional[str] = None,
    url: Optional[str] = None,
) -> Optional[str]:
    """
    Resolve an AWS stencil shape to an image data URI (legacy; prefer get_aws_icon_image_data).
    """
    img = get_aws_icon_image_data(shape_type, style_str, url)
    if img and img.data_uri:
        return img.data_uri
    return None


def get_aws_icon_image_data(
    shape_type: str,
    style_str: Optional[str] = None,
    url: Optional[str] = None,
):
    """
    Resolve an AWS stencil shape to ImageData (file_path URL from icon sources).

    Prefer a hit in ``_AWS4_ICON_MAP``; otherwise use aws4.xml fallbacks documented
    in the module docstring.

    Args:
        shape_type: Normalized shape type (e.g. mxgraph.aws4.lambda_function).
        style_str: Raw style string (to read resIcon for resourceIcon shapes).
        url: Unused (kept for API compatibility).

    Returns:
        ImageData with file_path set if the icon is found, else None.
    """
    if not is_aws_shape_type(shape_type):
        return None

    shape_type_lower = shape_type.lower()
    # aws4 group/groupCenter: container + small overlay via resolve_aws_group_metadata.
    if shape_type_lower in _AWS4_GROUP_SHAPE_TYPES:
        return None

    is_resource_icon_shape = "resourceicon" in shape_type_lower
    res_icon = _get_style_value(style_str, "resIcon")
    drawio_keys = _drawio_lookup_keys(shape_type_lower, res_icon)
    if not drawio_keys:
        return None

    # 1) Explicit map: URL icons or aws4.xml specs.
    for k in drawio_keys:
        spec = _AWS4_ICON_MAP.get(k)
        if not spec:
            continue
        if spec[0] == "aws4xml":
            img = _image_data_from_aws4xml_spec(
                spec, style_str, is_resource_icon_shape=is_resource_icon_shape
            )
            if img:
                return img
            continue
        ref = spec[1]
        return _image_data_from_ref(ref, cover_scale=_spec_cover_scale(spec))

    # 2) Illustration shapes not listed in the map (aws4.xml only).
    shape_suffix = shape_type.split(".")[-1] if "." in shape_type else shape_type
    if shape_suffix.startswith("illustration_"):
        shape_name = shape_suffix.replace("_", " ")
        illu_spec = _aws4_spec(
            shape_name, "none", "#879196", 100.0, 100.0
        )
        img = _image_data_from_aws4xml_spec(
            illu_spec, style_str, is_resource_icon_shape=is_resource_icon_shape
        )
        if img:
            return img

    # 3) Last resort: mxgraph.aws4.* not in ``_AWS4_ICON_MAP`` (new draw.io shapes). Prefer adding
    #    explicit ``_aws4_spec`` entries under AWS / Compute instead of relying on this.
    candidate_shape_names: List[str] = []
    for shape_key, res_key in drawio_keys:
        raw = res_key or shape_key
        suffix = raw.split(".")[-1] if "." in raw else raw
        if not suffix or suffix in {"resourceicon", "group", "groupcenter"}:
            continue
        candidate_shape_names.append(suffix.replace("_", " "))

    seen_shape_names: Set[str] = set()
    style_fill = _get_style_value(style_str, "fillColor")
    for shape_name in candidate_shape_names:
        if shape_name in seen_shape_names:
            continue
        seen_shape_names.add(shape_name)

        bg = "none"
        fg = style_fill or "#232F3D"
        if is_resource_icon_shape:
            bg = style_fill or "#232F3D"
            fg = "#FFFFFF"

        dyn_spec = _aws4_spec(shape_name, bg, fg, 64.0, 64.0)
        img = _image_data_from_aws4xml_spec(
            dyn_spec, style_str, is_resource_icon_shape=is_resource_icon_shape
        )
        if img:
            return img

    return None


def _build_shape_data_uri_from_aws4(
    *,
    shape_name: str,
    background_hex: str,
    background_gradient_hex: Optional[str] = None,
    gradient_direction: Optional[str] = None,
    foreground_hex: str,
    canvas_w: float,
    canvas_h: float,
) -> Optional[str]:
    """
    Build a data URI by fetching an aws4.xml shape and drawing it on a canvas.

    Small or very flat stencils are scaled up (uniform, centered) to fill ~92% of
    the canvas so SVG→PNG retains more detail on slide placement.
    """
    spec = _fetch_shape_spec_from_aws4(shape_name)
    if not spec:
        return None
    path_d, shape_w, shape_h = spec

    # Prevent clipping when a stencil shape is larger than requested canvas.
    effective_canvas_w = max(canvas_w, shape_w)
    effective_canvas_h = max(canvas_h, shape_h)

    # Uniform scale so the stencil uses most of the canvas (draw.io nominal w/h).
    # Wide/short shapes (e.g. elastic ip address) would otherwise leave most pixels as
    # background and look soft after SVG→PNG and slide scaling.
    margin = 0.92
    if shape_w > 0 and shape_h > 0:
        sx = (effective_canvas_w * margin) / shape_w
        sy = (effective_canvas_h * margin) / shape_h
        scale_fit = min(sx, sy)
        scale = 1.0 if scale_fit < 1.0 else scale_fit
    else:
        scale = 1.0
    path_transform = (
        f"translate({effective_canvas_w / 2.0:.3f} {effective_canvas_h / 2.0:.3f}) "
        f"scale({scale:.6f}) "
        f"translate({-shape_w / 2.0:.3f} {-shape_h / 2.0:.3f})"
    )

    bg_fill = background_hex
    defs = ""
    if (
        background_hex.lower() != "none"
        and background_gradient_hex
        and background_gradient_hex.lower() != "none"
    ):
        x1, y1, x2, y2 = _svg_gradient_vector_for_drawio_direction(gradient_direction)
        defs = (
            "<defs>"
            f'<linearGradient id="bgGrad" x1="{x1:.3f}" y1="{y1:.3f}" x2="{x2:.3f}" y2="{y2:.3f}">'
            f'<stop offset="0%" stop-color="{background_hex}"/>'
            f'<stop offset="100%" stop-color="{background_gradient_hex}"/>'
            "</linearGradient>"
            "</defs>"
        )
        bg_fill = "url(#bgGrad)"

    svg = (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {effective_canvas_w:.3f} {effective_canvas_h:.3f}">'
        f"{defs}"
        f'<rect x="0" y="0" width="{effective_canvas_w:.3f}" height="{effective_canvas_h:.3f}" fill="{bg_fill}"/>'
        f'<path d="{path_d}" transform="{path_transform}" fill="{foreground_hex}" fill-rule="evenodd"/>'
        "</svg>"
    )
    encoded = base64.b64encode(svg.encode("utf-8")).decode("ascii")
    return f"data:image/svg+xml;base64,{encoded}"


def _svg_gradient_vector_for_drawio_direction(direction: Optional[str]) -> tuple[float, float, float, float]:
    """
    Convert draw.io gradientDirection to SVG linearGradient vector.
    draw.io uses fillColor + gradientColor, where gradientDirection points to the gradientColor side.
    """
    direction_norm = (direction or "").strip().lower()
    if direction_norm == "north":
        return (0.0, 1.0, 0.0, 0.0)
    if direction_norm == "south":
        return (0.0, 0.0, 0.0, 1.0)
    if direction_norm == "east":
        return (0.0, 0.0, 1.0, 0.0)
    if direction_norm == "west":
        return (1.0, 0.0, 0.0, 0.0)
    return (0.0, 0.0, 0.0, 1.0)


def _fetch_shape_spec_from_aws4(shape_name: str) -> Optional[tuple[str, float, float]]:
    """
    Fetch and parse shape path data from draw.io official aws4.xml.

    Caches the XML document in memory after the first successful fetch and
    caches each shape's parsed path tuple so repeated icons do not re-scan XML.
    """
    if shape_name in _AWS4_SHAPE_SPEC_CACHE:
        return _AWS4_SHAPE_SPEC_CACHE[shape_name]

    xml_text = _get_aws4_xml_text()
    if not xml_text:
        return None

    shape_match = re.search(
        rf'(<shape[^>]*name="{re.escape(shape_name)}"[^>]*>)(.*?)</shape>',
        xml_text,
        re.IGNORECASE | re.DOTALL,
    )
    if not shape_match:
        _AWS4_SHAPE_SPEC_CACHE[shape_name] = None
        return None

    shape_tag = shape_match.group(1)
    shape_body = shape_match.group(2)
    w_match = re.search(r'\bw="([^"]+)"', shape_tag)
    h_match = re.search(r'\bh="([^"]+)"', shape_tag)
    if not w_match or not h_match:
        _AWS4_SHAPE_SPEC_CACHE[shape_name] = None
        return None
    try:
        shape_w = float(w_match.group(1))
        shape_h = float(h_match.group(1))
    except ValueError:
        _AWS4_SHAPE_SPEC_CACHE[shape_name] = None
        return None

    path_match = re.search(
        r"<path>(.*?)</path>", shape_body, re.IGNORECASE | re.DOTALL
    )
    if not path_match:
        _AWS4_SHAPE_SPEC_CACHE[shape_name] = None
        return None

    commands: List[str] = []
    for tag, attrs in re.findall(
        r"<(move|line|curve|arc|close)\b([^>]*)/?>", path_match.group(1), re.IGNORECASE
    ):
        tag = tag.lower()
        kv = dict(re.findall(r'(x1|y1|x2|y2|x3|y3|x|y)="([^"]+)"', attrs))
        if tag == "move" and "x" in kv and "y" in kv:
            commands.append(f'M {kv["x"]} {kv["y"]}')
        elif tag == "line" and "x" in kv and "y" in kv:
            commands.append(f'L {kv["x"]} {kv["y"]}')
        elif tag == "curve" and all(
            k in kv for k in ("x1", "y1", "x2", "y2", "x3", "y3")
        ):
            commands.append(
                f'C {kv["x1"]} {kv["y1"]} {kv["x2"]} {kv["y2"]} {kv["x3"]} {kv["y3"]}'
            )
        elif tag == "arc":
            arc_kv = dict(
                re.findall(
                    r'(rx|ry|x-axis-rotation|large-arc-flag|sweep-flag|x|y)="([^"]+)"',
                    attrs,
                )
            )
            if all(
                k in arc_kv
                for k in (
                    "rx",
                    "ry",
                    "x-axis-rotation",
                    "large-arc-flag",
                    "sweep-flag",
                    "x",
                    "y",
                )
            ):
                commands.append(
                    f'A {arc_kv["rx"]} {arc_kv["ry"]} {arc_kv["x-axis-rotation"]} '
                    f'{arc_kv["large-arc-flag"]} {arc_kv["sweep-flag"]} {arc_kv["x"]} {arc_kv["y"]}'
                )
        elif tag == "close":
            commands.append("Z")

    if not commands:
        _AWS4_SHAPE_SPEC_CACHE[shape_name] = None
        return None
    result: tuple[str, float, float] = (" ".join(commands), shape_w, shape_h)
    _AWS4_SHAPE_SPEC_CACHE[shape_name] = result
    return result
