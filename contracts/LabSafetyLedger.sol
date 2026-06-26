// SPDX-License-Identifier: MIT
pragma solidity ^0.8.11;

contract LabSafetyLedger {
    address public owner;
    mapping(address => bool) private operators;

    struct Chemical {
        string chemicalId;
        string chemicalName;
        string hazardLevel;
        string labName;
        string custodian;
        string status;
        uint256 createdAt;
        address creator;
        bool exists;
    }

    struct SafetyRecord {
        string action;
        string operatorName;
        string location;
        string quantity;
        string note;
        string dataHash;
        bool warning;
        uint256 timestamp;
        address reporter;
    }

    string[] private chemicalIds;
    mapping(string => Chemical) private chemicals;
    mapping(string => SafetyRecord[]) private records;

    event OperatorChanged(address indexed operator, bool enabled);
    event ChemicalRegistered(
        string indexed chemicalId,
        string chemicalName,
        string hazardLevel,
        string labName,
        uint256 createdAt,
        address indexed creator
    );
    event SafetyRecordAdded(
        string indexed chemicalId,
        string action,
        string location,
        string quantity,
        bool warning,
        string dataHash,
        uint256 timestamp,
        address indexed reporter
    );

    modifier onlyOwner() {
        require(msg.sender == owner, "only owner");
        _;
    }

    modifier onlyOperator() {
        require(operators[msg.sender], "only operator");
        _;
    }

    constructor() {
        owner = msg.sender;
        operators[msg.sender] = true;
        emit OperatorChanged(msg.sender, true);
    }

    function setOperator(address operator, bool enabled) external onlyOwner {
        operators[operator] = enabled;
        emit OperatorChanged(operator, enabled);
    }

    function isOperator(address operator) external view returns (bool) {
        return operators[operator];
    }

    function registerChemical(
        string memory chemicalId,
        string memory chemicalName,
        string memory hazardLevel,
        string memory labName,
        string memory custodian
    ) external onlyOperator {
        require(bytes(chemicalId).length > 0, "empty chemicalId");
        require(!chemicals[chemicalId].exists, "chemical exists");

        chemicals[chemicalId] = Chemical(
            chemicalId,
            chemicalName,
            hazardLevel,
            labName,
            custodian,
            "REGISTERED",
            block.timestamp,
            msg.sender,
            true
        );
        chemicalIds.push(chemicalId);
        emit ChemicalRegistered(chemicalId, chemicalName, hazardLevel, labName, block.timestamp, msg.sender);
    }

    function addSafetyRecord(
        string memory chemicalId,
        string memory action,
        string memory operatorName,
        string memory location,
        string memory quantity,
        string memory note,
        string memory dataHash,
        bool warning
    ) external onlyOperator {
        require(chemicals[chemicalId].exists, "chemical not found");

        chemicals[chemicalId].status = action;
        records[chemicalId].push(
            SafetyRecord(
                action,
                operatorName,
                location,
                quantity,
                note,
                dataHash,
                warning,
                block.timestamp,
                msg.sender
            )
        );
        emit SafetyRecordAdded(chemicalId, action, location, quantity, warning, dataHash, block.timestamp, msg.sender);
    }

    function chemicalCount() external view returns (uint256) {
        return chemicalIds.length;
    }

    function chemicalIdAt(uint256 index) external view returns (string memory) {
        require(index < chemicalIds.length, "index out of range");
        return chemicalIds[index];
    }

    function getChemical(string memory chemicalId)
        external
        view
        returns (
            bool exists,
            string memory chemicalName,
            string memory hazardLevel,
            string memory labName,
            string memory custodian,
            string memory status,
            uint256 createdAt,
            address creator
        )
    {
        Chemical storage item = chemicals[chemicalId];
        return (
            item.exists,
            item.chemicalName,
            item.hazardLevel,
            item.labName,
            item.custodian,
            item.status,
            item.createdAt,
            item.creator
        );
    }

    function recordCount(string memory chemicalId) external view returns (uint256) {
        return records[chemicalId].length;
    }

    function getRecord(string memory chemicalId, uint256 index)
        external
        view
        returns (
            string memory action,
            string memory operatorName,
            string memory location,
            string memory quantity,
            string memory note,
            string memory dataHash,
            bool warning,
            uint256 timestamp,
            address reporter
        )
    {
        require(index < records[chemicalId].length, "index out of range");
        SafetyRecord storage item = records[chemicalId][index];
        return (
            item.action,
            item.operatorName,
            item.location,
            item.quantity,
            item.note,
            item.dataHash,
            item.warning,
            item.timestamp,
            item.reporter
        );
    }
}
