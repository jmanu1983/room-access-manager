"""
AEOS SOAP Web Services Client — Visitor and access management.

Connects to the Nedap AEOS aeosws WSDL endpoint and provides methods
for managing temporary visitor access linked to calendar bookings.

AEOS SOAP operations used:
    - VisitorAdd          → Create a temporary visitor carrier
    - VisitorChange       → Update visitor validity dates
    - findVisitor         → Search for existing visitors
    - CarrierIdBlock      → Block a carrier (revoke access)
    - CarrierIdUnBlock    → Unblock a carrier (restore access)
    - findTemplate        → Discover authorisation templates
    - findEntrance        → Discover entrances/doors
    - findEvent           → Verify access events

AEOS data model (from WSDL):
    VisitorInfo extends PersonInfo extends CarrierInfo:
        - Id, CarrierType, ArrivalDateTime, LeaveDateTime
        - LastName, FirstName, PersonnelNo, Email, PhoneNo
        - ContactPersonId, Company
    AccessPointInfo:
        - Id, Name, HostName, Type, EntranceId
    EntranceInfo:
        - Id, Name, Location, Description, UnitOfAuthType
    TemplateInfo:
        - Id, Name, Description, UnitOfAuthType, TemplateItem[]
"""

import logging
import os
from datetime import datetime
from typing import Optional

from zeep import Client as SoapClient
from zeep.transports import Transport
from requests import Session as RequestsSession

logger = logging.getLogger("aeos-client")


class AeosClient:
    """AEOS SOAP web services client for visitor access management."""

    def __init__(self):
        self.wsdl_url = os.getenv("AEOS_WSDL_URL", "https://localhost:8443/aeosws?wsdl")
        self.username = os.getenv("AEOS_WS_USER", "")
        self.password = os.getenv("AEOS_WS_PASSWORD", "")
        self.verify_ssl = os.getenv("AEOS_WS_VERIFY_SSL", "false").lower() in ("true", "1")
        self._client: Optional[SoapClient] = None

    def _get_client(self) -> SoapClient:
        """Create or return cached Zeep SOAP client."""
        if self._client is None:
            session = RequestsSession()
            session.verify = self.verify_ssl
            if self.username:
                session.auth = (self.username, self.password)
            transport = Transport(session=session, timeout=15, operation_timeout=15)
            self._client = SoapClient(wsdl=self.wsdl_url, transport=transport)
            logger.info("AEOS SOAP client connected: %s", self.wsdl_url)
        return self._client

    def test_connection(self) -> bool:
        """Test AEOS SOAP connectivity."""
        try:
            self._get_client()
            return True
        except Exception as exc:
            logger.error("AEOS connection test failed: %s", exc)
            return False

    # ------------------------------------------------------------------
    # Visitor management
    # ------------------------------------------------------------------

    def add_visitor(
        self,
        last_name: str,
        first_name: str,
        email: str,
        company: str,
        arrival: datetime,
        leave: datetime,
        contact_person_id: int = None,
        template_id: int = None,
    ) -> Optional[int]:
        """
        Create a visitor in AEOS via VisitorAdd SOAP operation.

        Returns the AEOS CarrierId of the newly created visitor,
        or None if the operation failed.

        Maps to WSDL VisitorInfo:
            LastName, FirstName, Email, Company,
            ArrivalDateTime, LeaveDateTime, ContactPersonId
        """
        client = self._get_client()
        try:
            visitor_info = {
                "LastName": last_name,
                "FirstName": first_name,
                "Email": email,
                "ArrivalDateTime": arrival,
                "LeaveDateTime": leave,
                "Company": company,
            }
            if contact_person_id:
                visitor_info["ContactPersonId"] = contact_person_id

            result = client.service.addVisitor(VisitorInfo=visitor_info)

            carrier_id = getattr(result, "Id", None)
            logger.info(
                "AEOS VisitorAdd: %s %s [%s] → CarrierId=%s (valid %s → %s)",
                first_name, last_name, email, carrier_id,
                arrival.isoformat(), leave.isoformat(),
            )

            # Assign template if specified
            if carrier_id and template_id:
                self._assign_template(carrier_id, template_id)

            return carrier_id

        except Exception as exc:
            logger.error("AEOS VisitorAdd failed for %s %s: %s", first_name, last_name, exc)
            return None

    def find_visitor_by_email(self, email: str) -> Optional[dict]:
        """
        Search for an existing visitor by email via findVisitor.

        Returns dict with AEOS VisitorInfo fields, or None.
        """
        client = self._get_client()
        try:
            result = client.service.findVisitor(
                VisitorSearchInfo={
                    "VisitorInfo": {"Email": email},
                }
            )
            if result:
                vis = result[0]
                return {
                    "Id": getattr(vis, "Id", None),
                    "LastName": getattr(vis, "LastName", ""),
                    "FirstName": getattr(vis, "FirstName", ""),
                    "Email": getattr(vis, "Email", ""),
                    "Company": getattr(vis, "Company", ""),
                    "ArrivalDateTime": getattr(vis, "ArrivalDateTime", None),
                    "LeaveDateTime": getattr(vis, "LeaveDateTime", None),
                }
            return None
        except Exception as exc:
            logger.error("AEOS findVisitor failed for %s: %s", email, exc)
            return None

    def update_visitor_dates(
        self,
        carrier_id: int,
        arrival: datetime,
        leave: datetime,
    ) -> bool:
        """
        Update a visitor's validity dates via VisitorChange.

        Maps to WSDL VisitorInfo.ArrivalDateTime / LeaveDateTime.
        """
        client = self._get_client()
        try:
            client.service.changeVisitor(VisitorInfo={
                "Id": carrier_id,
                "ArrivalDateTime": arrival,
                "LeaveDateTime": leave,
            })
            logger.info("AEOS VisitorChange: CarrierId=%d → %s to %s",
                        carrier_id, arrival.isoformat(), leave.isoformat())
            return True
        except Exception as exc:
            logger.error("AEOS VisitorChange failed for CarrierId=%d: %s", carrier_id, exc)
            return False

    def block_carrier(self, carrier_id: int) -> bool:
        """
        Block a carrier in AEOS via CarrierIdBlock.

        This immediately revokes all access for the carrier.
        Used when a meeting ends to remove temporary access.
        """
        client = self._get_client()
        try:
            client.service.blockCarrier(
                CarrierIdBlock={"CarrierId": carrier_id}
            )
            logger.info("AEOS CarrierIdBlock: CarrierId=%d", carrier_id)
            return True
        except Exception as exc:
            logger.error("AEOS blockCarrier failed for CarrierId=%d: %s", carrier_id, exc)
            return False

    def unblock_carrier(self, carrier_id: int) -> bool:
        """
        Unblock a carrier in AEOS via CarrierIdUnBlock.

        Used to restore access for a rescheduled or extended meeting.
        """
        client = self._get_client()
        try:
            client.service.unblockCarrier(CarrierIdUnBlock=carrier_id)
            logger.info("AEOS CarrierIdUnBlock: CarrierId=%d", carrier_id)
            return True
        except Exception as exc:
            logger.error("AEOS unblockCarrier failed for CarrierId=%d: %s", carrier_id, exc)
            return False

    def _assign_template(self, carrier_id: int, template_id: int) -> bool:
        """Assign an authorisation template to a carrier."""
        client = self._get_client()
        try:
            client.service.addCarrierAuthorisation({
                "CarrierId": carrier_id,
                "TemplateId": template_id,
            })
            logger.info("AEOS template %d assigned to CarrierId=%d", template_id, carrier_id)
            return True
        except Exception as exc:
            logger.warning("Template assignment failed for CarrierId=%d: %s", carrier_id, exc)
            return False

    # ------------------------------------------------------------------
    # Discovery
    # ------------------------------------------------------------------

    def find_templates(self, name_filter: str = "*") -> list[dict]:
        """
        List authorisation templates via findTemplate.

        Returns TemplateInfo: Id, Name, Description, UnitOfAuthType.
        """
        client = self._get_client()
        try:
            result = client.service.findTemplate(
                TemplateSearchInfo={"Name": name_filter}
            )
            return [
                {
                    "Id": getattr(t, "Id", None),
                    "Name": getattr(t, "Name", ""),
                    "Description": getattr(t, "Description", ""),
                }
                for t in (result or [])
            ]
        except Exception as exc:
            logger.error("AEOS findTemplate failed: %s", exc)
            return []

    def find_entrances(self, name_filter: str = "*") -> list[dict]:
        """
        List entrances via findEntrance.

        Returns EntranceInfo: Id, Name, Location, Description.
        """
        client = self._get_client()
        try:
            result = client.service.findEntrance(
                EntranceSearchInfo={"Name": name_filter}
            )
            return [
                {
                    "Id": getattr(e, "Id", None),
                    "Name": getattr(e, "Name", ""),
                    "Location": getattr(e, "Location", ""),
                    "Description": getattr(e, "Description", ""),
                }
                for e in (result or [])
            ]
        except Exception as exc:
            logger.error("AEOS findEntrance failed: %s", exc)
            return []
