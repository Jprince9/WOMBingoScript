/**
 * 
 * @customfunction
 */
async function updateAll(){
  const baseUrl = "https://api.wiseoldman.net/v2/players/"
  const competitionEndpoint = "/competitions/standings?status=ongoing"
  const options = {
    'method' : 'get',
    'contentType' : 'application/json'
  }

  const playerList = ['spo0n me', 'wild chickie', 'juicy big', 'apesto', 'bmulz', 'f e l o n y', 'cosmikal', 'fatlard123', 'jimmy haslam', 'l evii'];
  var result = {}
  for(var player in playerList){
    var url = baseUrl + playerList[player].replaceAll(" ", "%20") + competitionEndpoint
    console.log(url);
    result[playerList[player]] = await getXp(url, options);
  }
  buildSheet(result);
}

/**
 * @customfunction
 */
async function getXp(url, options){
  var response = await UrlFetchApp.fetch(url, options).toString()
  response = JSON.parse(response.replace(/'/g, '"'))
  return {
    "agilityxp": response.find(x => x.competitionId == "105892").progress.gained,
    "miningxp": response.find(x => x.competitionId == "105891").progress.gained,
    "firemakingxp": response.find(x => x.competitionId == "105889").progress.gained,
    "woodcuttingxp": response.find(x => x.competitionId == "105885").progress.gained,
    "runecraftingxp": response.find(x => x.competitionId == "105883").progress.gained,
    "thievingxp": response.find(x => x.competitionId == "105879").progress.gained,
    "fishingxp": response.find(x => x.competitionId == "105877").progress.gained,
    "hunterxp": response.find(x => x.competitionId == "105873").progress.gained,
    "gotr": response.find(x => x.competitionId == "105897").progress.gained,
    "zalcano": response.find(x => x.competitionId == "105896").progress.gained,
    "wintertodt": response.find(x => x.competitionId == "105895").progress.gained,
    "temp": response.find(x => x.competitionId == "105893").progress.gained
  }
}

function buildSheet(playerxp){
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

    if(sheet != null){
    sheet.getRange('b31').setValue(playerxp['spo0n me'].hunterxp);
    sheet.getRange('b32').setValue(playerxp['spo0n me'].thievingxp);
    sheet.getRange('b33').setValue(playerxp['spo0n me'].fishingxp);
    sheet.getRange('b34').setValue(playerxp['spo0n me'].runecraftingxp);
    sheet.getRange('b35').setValue(playerxp['spo0n me'].agilityxp);
    sheet.getRange('b36').setValue(playerxp['spo0n me'].woodcuttingxp);
    sheet.getRange('b37').setValue(playerxp['spo0n me'].miningxp);
    sheet.getRange('b38').setValue(playerxp['spo0n me'].firemakingxp);
    sheet.getRange('b47').setValue(playerxp['spo0n me'].gotr)
    sheet.getRange('b48').setValue(playerxp['spo0n me'].temp)
    sheet.getRange('b49').setValue(playerxp['spo0n me'].wintertodt)
    sheet.getRange('b50').setValue(playerxp['spo0n me'].zalcano)



    sheet.getRange('c31').setValue(playerxp['juicy big'].hunterxp);
    sheet.getRange('c32').setValue(playerxp['juicy big'].thievingxp);
    sheet.getRange('c33').setValue(playerxp['juicy big'].fishingxp);
    sheet.getRange('c34').setValue(playerxp['juicy big'].runecraftingxp);
    sheet.getRange('c35').setValue(playerxp['juicy big'].agilityxp);
    sheet.getRange('c36').setValue(playerxp['juicy big'].woodcuttingxp);
    sheet.getRange('c37').setValue(playerxp['juicy big'].miningxp);
    sheet.getRange('c38').setValue(playerxp['juicy big'].firemakingxp);
    sheet.getRange('c47').setValue(playerxp['juicy big'].gotr)
    sheet.getRange('c48').setValue(playerxp['juicy big'].temp)
    sheet.getRange('c49').setValue(playerxp['juicy big'].wintertodt)
    sheet.getRange('c50').setValue(playerxp['juicy big'].zalcano)



    sheet.getRange('d31').setValue(playerxp['wild chickie'].hunterxp);
    sheet.getRange('d32').setValue(playerxp['wild chickie'].thievingxp);
    sheet.getRange('d33').setValue(playerxp['wild chickie'].fishingxp);
    sheet.getRange('d34').setValue(playerxp['wild chickie'].runecraftingxp);
    sheet.getRange('d35').setValue(playerxp['wild chickie'].agilityxp);
    sheet.getRange('d36').setValue(playerxp['wild chickie'].woodcuttingxp);
    sheet.getRange('d37').setValue(playerxp['wild chickie'].miningxp);
    sheet.getRange('d38').setValue(playerxp['wild chickie'].firemakingxp);
    sheet.getRange('d47').setValue(playerxp['wild chickie'].gotr);
    sheet.getRange('d48').setValue(playerxp['wild chickie'].temp);
    sheet.getRange('d49').setValue(playerxp['wild chickie'].wintertodt);
    sheet.getRange('d50').setValue(playerxp['wild chickie'].zalcano);



    sheet.getRange('e31').setValue(playerxp['apesto'].hunterxp);
    sheet.getRange('e32').setValue(playerxp['apesto'].thievingxp);
    sheet.getRange('e33').setValue(playerxp['apesto'].fishingxp);
    sheet.getRange('e34').setValue(playerxp['apesto'].runecraftingxp);
    sheet.getRange('e35').setValue(playerxp['apesto'].agilityxp);
    sheet.getRange('e36').setValue(playerxp['apesto'].woodcuttingxp);
    sheet.getRange('e37').setValue(playerxp['apesto'].miningxp);
    sheet.getRange('e38').setValue(playerxp['apesto'].firemakingxp);
    sheet.getRange('e47').setValue(playerxp['apesto'].gotr)
    sheet.getRange('e48').setValue(playerxp['apesto'].temp)
    sheet.getRange('e49').setValue(playerxp['apesto'].wintertodt)
    sheet.getRange('e50').setValue(playerxp['apesto'].zalcano)
    
    sheet.getRange('k31').setValue(playerxp['bmulz'].hunterxp);
    sheet.getRange('k32').setValue(playerxp['bmulz'].thievingxp);
    sheet.getRange('k33').setValue(playerxp['bmulz'].fishingxp);
    sheet.getRange('k34').setValue(playerxp['bmulz'].runecraftingxp);
    sheet.getRange('k35').setValue(playerxp['bmulz'].agilityxp);
    sheet.getRange('k36').setValue(playerxp['bmulz'].woodcuttingxp);
    sheet.getRange('k37').setValue(playerxp['bmulz'].miningxp);
    sheet.getRange('k38').setValue(playerxp['bmulz'].firemakingxp);
    sheet.getRange('k47').setValue(playerxp['bmulz'].gotr)
    sheet.getRange('k48').setValue(playerxp['bmulz'].temp)
    sheet.getRange('k49').setValue(playerxp['bmulz'].wintertodt)
    sheet.getRange('k50').setValue(playerxp['bmulz'].zalcano)

    sheet.getRange('l31').setValue(playerxp['f e l o n y'].hunterxp);
    sheet.getRange('l32').setValue(playerxp['f e l o n y'].thievingxp);
    sheet.getRange('l33').setValue(playerxp['f e l o n y'].fishingxp);
    sheet.getRange('l34').setValue(playerxp['f e l o n y'].runecraftingxp);
    sheet.getRange('l35').setValue(playerxp['f e l o n y'].agilityxp);
    sheet.getRange('l36').setValue(playerxp['f e l o n y'].woodcuttingxp);
    sheet.getRange('l37').setValue(playerxp['f e l o n y'].miningxp);
    sheet.getRange('l38').setValue(playerxp['f e l o n y'].firemakingxp);
    sheet.getRange('l47').setValue(playerxp['f e l o n y'].gotr)
    sheet.getRange('l48').setValue(playerxp['f e l o n y'].temp)
    sheet.getRange('l49').setValue(playerxp['f e l o n y'].wintertodt)
    sheet.getRange('l50').setValue(playerxp['f e l o n y'].zalcano)

    sheet.getRange('m31').setValue(playerxp['cosmikal'].hunterxp);
    sheet.getRange('m32').setValue(playerxp['cosmikal'].thievingxp);
    sheet.getRange('m33').setValue(playerxp['cosmikal'].fishingxp);
    sheet.getRange('m34').setValue(playerxp['cosmikal'].runecraftingxp);
    sheet.getRange('m35').setValue(playerxp['cosmikal'].agilityxp);
    sheet.getRange('m36').setValue(playerxp['cosmikal'].woodcuttingxp);
    sheet.getRange('m37').setValue(playerxp['cosmikal'].miningxp);
    sheet.getRange('m38').setValue(playerxp['cosmikal'].firemakingxp);
    sheet.getRange('m47').setValue(playerxp['cosmikal'].gotr)
    sheet.getRange('m48').setValue(playerxp['cosmikal'].temp)
    sheet.getRange('m49').setValue(playerxp['cosmikal'].wintertodt)
    sheet.getRange('m50').setValue(playerxp['cosmikal'].zalcano)

    sheet.getRange('n31').setValue(playerxp['fatlard123'].hunterxp);
    sheet.getRange('n32').setValue(playerxp['fatlard123'].thievingxp);
    sheet.getRange('n33').setValue(playerxp['fatlard123'].fishingxp);
    sheet.getRange('n34').setValue(playerxp['fatlard123'].runecraftingxp);
    sheet.getRange('n35').setValue(playerxp['fatlard123'].agilityxp);
    sheet.getRange('n36').setValue(playerxp['fatlard123'].woodcuttingxp);
    sheet.getRange('n37').setValue(playerxp['fatlard123'].miningxp);
    sheet.getRange('n38').setValue(playerxp['fatlard123'].firemakingxp);
    sheet.getRange('n47').setValue(playerxp['fatlard123'].gotr)
    sheet.getRange('n48').setValue(playerxp['fatlard123'].temp)
    sheet.getRange('n49').setValue(playerxp['fatlard123'].wintertodt)
    sheet.getRange('n50').setValue(playerxp['fatlard123'].zalcano)

    sheet.getRange('o31').setValue(playerxp['jimmy haslam'].hunterxp);
    sheet.getRange('o32').setValue(playerxp['jimmy haslam'].thievingxp);
    sheet.getRange('o33').setValue(playerxp['jimmy haslam'].fishingxp);
    sheet.getRange('o34').setValue(playerxp['jimmy haslam'].runecraftingxp);
    sheet.getRange('o35').setValue(playerxp['jimmy haslam'].agilityxp);
    sheet.getRange('o36').setValue(playerxp['jimmy haslam'].woodcuttingxp);
    sheet.getRange('o37').setValue(playerxp['jimmy haslam'].miningxp);
    sheet.getRange('o38').setValue(playerxp['jimmy haslam'].firemakingxp);
    sheet.getRange('o47').setValue(playerxp['jimmy haslam'].gotr)
    sheet.getRange('o48').setValue(playerxp['jimmy haslam'].temp)
    sheet.getRange('o49').setValue(playerxp['jimmy haslam'].wintertodt)
    sheet.getRange('o50').setValue(playerxp['jimmy haslam'].zalcano)

    sheet.getRange('p31').setValue(playerxp['l evii'].hunterxp);
    sheet.getRange('p32').setValue(playerxp['l evii'].thievingxp);
    sheet.getRange('p33').setValue(playerxp['l evii'].fishingxp);
    sheet.getRange('p34').setValue(playerxp['l evii'].runecraftingxp);
    sheet.getRange('p35').setValue(playerxp['l evii'].agilityxp);
    sheet.getRange('p36').setValue(playerxp['l evii'].woodcuttingxp);
    sheet.getRange('p37').setValue(playerxp['l evii'].miningxp);
    sheet.getRange('p38').setValue(playerxp['l evii'].firemakingxp);
    sheet.getRange('p47').setValue(playerxp['l evii'].gotr)
    sheet.getRange('p48').setValue(playerxp['l evii'].temp)
    sheet.getRange('p49').setValue(playerxp['l evii'].wintertodt)
    sheet.getRange('p50').setValue(playerxp['l evii'].zalcano)
  }
}
