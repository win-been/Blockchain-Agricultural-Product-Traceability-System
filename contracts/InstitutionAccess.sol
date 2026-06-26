// SPDX-License-Identifier: MIT
pragma solidity ^0.8.11;

contract InstitutionAccess {
    address public owner;

    struct Institution {
        string orgId;
        string orgName;
        string licenseNo;
        string qualificationHash;
        string status;
        string reason;
        uint256 updatedAt;
        address operator;
        bool exists;
    }

    string[] private orgIds;
    mapping(string => Institution) private institutions;

    event EnterpriseApplied(string indexed orgId, string orgName, string licenseNo, address indexed operator);
    event QualificationUploaded(string indexed orgId, string qualificationHash, address indexed operator);
    event PermissionChanged(string indexed orgId, string status, string reason, address indexed operator);

    modifier onlyOwner() {
        require(msg.sender == owner, "only owner");
        _;
    }

    constructor() {
        owner = msg.sender;
    }

    function applyEnterprise(
        string memory orgId,
        string memory orgName,
        string memory licenseNo
    ) external {
        require(bytes(orgId).length > 0, "empty orgId");
        require(!institutions[orgId].exists, "org exists");

        institutions[orgId] = Institution(
            orgId,
            orgName,
            licenseNo,
            "",
            "APPLIED",
            "submitted",
            block.timestamp,
            msg.sender,
            true
        );
        orgIds.push(orgId);
        emit EnterpriseApplied(orgId, orgName, licenseNo, msg.sender);
    }

    function uploadQualification(
        string memory orgId,
        string memory qualificationHash
    ) external {
        require(institutions[orgId].exists, "org not found");

        institutions[orgId].qualificationHash = qualificationHash;
        institutions[orgId].status = "QUALIFIED";
        institutions[orgId].reason = "qualification uploaded";
        institutions[orgId].updatedAt = block.timestamp;
        institutions[orgId].operator = msg.sender;
        emit QualificationUploaded(orgId, qualificationHash, msg.sender);
    }

    function changePermission(
        string memory orgId,
        string memory status,
        string memory reason
    ) external onlyOwner {
        require(institutions[orgId].exists, "org not found");

        institutions[orgId].status = status;
        institutions[orgId].reason = reason;
        institutions[orgId].updatedAt = block.timestamp;
        institutions[orgId].operator = msg.sender;
        emit PermissionChanged(orgId, status, reason, msg.sender);
    }

    function orgCount() external view returns (uint256) {
        return orgIds.length;
    }

    function orgIdAt(uint256 index) external view returns (string memory) {
        require(index < orgIds.length, "index out of range");
        return orgIds[index];
    }

    function getInstitution(string memory orgId)
        external
        view
        returns (
            bool exists,
            string memory orgName,
            string memory licenseNo,
            string memory qualificationHash,
            string memory status,
            string memory reason,
            uint256 updatedAt,
            address operator
        )
    {
        Institution storage item = institutions[orgId];
        return (
            item.exists,
            item.orgName,
            item.licenseNo,
            item.qualificationHash,
            item.status,
            item.reason,
            item.updatedAt,
            item.operator
        );
    }
}
