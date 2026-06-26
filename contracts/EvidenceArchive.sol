// SPDX-License-Identifier: MIT
pragma solidity ^0.8.11;

contract EvidenceArchive {
    struct Evidence {
        string evidenceId;
        string fileName;
        string fileHash;
        string bizType;
        string relatedId;
        string uploaderName;
        uint256 timestamp;
        address uploader;
        bool exists;
    }

    string[] private evidenceIds;
    mapping(string => Evidence) private evidences;
    mapping(string => string) private hashToEvidenceId;

    event EvidenceUploaded(
        string indexed evidenceId,
        string fileHash,
        string bizType,
        string relatedId,
        address indexed uploader
    );

    function uploadEvidence(
        string memory evidenceId,
        string memory fileName,
        string memory fileHash,
        string memory bizType,
        string memory relatedId,
        string memory uploaderName
    ) external {
        require(bytes(evidenceId).length > 0, "empty evidenceId");
        require(!evidences[evidenceId].exists, "evidence exists");

        evidences[evidenceId] = Evidence(
            evidenceId,
            fileName,
            fileHash,
            bizType,
            relatedId,
            uploaderName,
            block.timestamp,
            msg.sender,
            true
        );
        hashToEvidenceId[fileHash] = evidenceId;
        evidenceIds.push(evidenceId);
        emit EvidenceUploaded(evidenceId, fileHash, bizType, relatedId, msg.sender);
    }

    function evidenceCount() external view returns (uint256) {
        return evidenceIds.length;
    }

    function evidenceIdAt(uint256 index) external view returns (string memory) {
        require(index < evidenceIds.length, "index out of range");
        return evidenceIds[index];
    }

    function verifyHash(string memory fileHash)
        external
        view
        returns (bool matched, string memory evidenceId)
    {
        string memory id = hashToEvidenceId[fileHash];
        return (bytes(id).length > 0, id);
    }

    function getEvidence(string memory evidenceId)
        external
        view
        returns (
            bool exists,
            string memory fileName,
            string memory fileHash,
            string memory bizType,
            string memory relatedId,
            string memory uploaderName,
            uint256 timestamp,
            address uploader
        )
    {
        Evidence storage item = evidences[evidenceId];
        return (
            item.exists,
            item.fileName,
            item.fileHash,
            item.bizType,
            item.relatedId,
            item.uploaderName,
            item.timestamp,
            item.uploader
        );
    }
}
