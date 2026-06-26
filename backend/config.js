module.exports = {
  port: Number(process.env.PORT || 8787),
  webaseFront: process.env.WEBASE_FRONT || "http://192.168.58.131:5002/WeBASE-Front",
  webaseContractPage: process.env.WEBASE_CONTRACT_PAGE || "http://192.168.58.131:5002/WeBASE-Front/#/contract",
  webaseWeb: process.env.WEBASE_WEB || "http://192.168.58.131:5000",
  groupId: process.env.WEBASE_GROUP_ID || "group0",
  contractName: "LabSafetyLedger",
  contractPath: "/",
  contractAddress: process.env.CONTRACT_ADDRESS || "0x31ed5233b81c79d5adddeef991f531a9bbc2ad01",
  user: process.env.WEBASE_USER || "0x7b1bb0dc2db5207bfba4409163d767dec6766ed8"
};
