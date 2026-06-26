// SPDX-License-Identifier: MIT
pragma solidity ^0.8.11;

contract UserIdentity {
    address public owner;

    struct UserProfile {
        string userId;
        string userName;
        string role;
        string orgId;
        string status;
        address account;
        uint256 updatedAt;
        address operator;
        bool exists;
    }

    string[] private userIds;
    mapping(string => UserProfile) private users;
    mapping(address => string) private accountToUserId;

    event UserRegistered(string indexed userId, string userName, string role, address indexed account);
    event RoleChanged(string indexed userId, string role, string status, address indexed operator);
    event UserDeactivated(string indexed userId, string reason, address indexed operator);

    modifier onlyOwner() {
        require(msg.sender == owner, "only owner");
        _;
    }

    constructor() {
        owner = msg.sender;
    }

    function registerUser(
        string memory userId,
        string memory userName,
        string memory role,
        string memory orgId,
        address account
    ) external onlyOwner {
        require(bytes(userId).length > 0, "empty userId");
        require(!users[userId].exists, "user exists");

        users[userId] = UserProfile(
            userId,
            userName,
            role,
            orgId,
            "ACTIVE",
            account,
            block.timestamp,
            msg.sender,
            true
        );
        accountToUserId[account] = userId;
        userIds.push(userId);
        emit UserRegistered(userId, userName, role, account);
    }

    function updateRole(
        string memory userId,
        string memory role,
        string memory status
    ) external onlyOwner {
        require(users[userId].exists, "user not found");

        users[userId].role = role;
        users[userId].status = status;
        users[userId].updatedAt = block.timestamp;
        users[userId].operator = msg.sender;
        emit RoleChanged(userId, role, status, msg.sender);
    }

    function deactivateUser(string memory userId, string memory reason) external onlyOwner {
        require(users[userId].exists, "user not found");

        users[userId].status = "DISABLED";
        users[userId].updatedAt = block.timestamp;
        users[userId].operator = msg.sender;
        emit UserDeactivated(userId, reason, msg.sender);
    }

    function userCount() external view returns (uint256) {
        return userIds.length;
    }

    function userIdAt(uint256 index) external view returns (string memory) {
        require(index < userIds.length, "index out of range");
        return userIds[index];
    }

    function getUser(string memory userId)
        external
        view
        returns (
            bool exists,
            string memory userName,
            string memory role,
            string memory orgId,
            string memory status,
            address account,
            uint256 updatedAt,
            address operator
        )
    {
        UserProfile storage item = users[userId];
        return (
            item.exists,
            item.userName,
            item.role,
            item.orgId,
            item.status,
            item.account,
            item.updatedAt,
            item.operator
        );
    }

    function userIdOf(address account) external view returns (string memory) {
        return accountToUserId[account];
    }
}
