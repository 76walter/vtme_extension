const https = require('https');
const fs = require('fs');

const actualUrl = "https://onedrive.live.com/:x:/g/personal/0dd5456ada276c57/IQD6b3j70yhGT4gbr65hgsj1ATOMTVDIdnDigdQgWecXNik?download=1";

https.get(actualUrl, (res) => {
    if (res.statusCode >= 300 && res.statusCode < 400 && res.headers.location) {
        let loc = res.headers.location;
        if (loc.startsWith('/')) {
            loc = 'https://onedrive.live.com' + loc;
        }
        https.get(loc, (res2) => {
            let data = [];
            res2.on('data', chunk => data.push(chunk));
            res2.on('end', () => {
                const buffer = Buffer.concat(data);
                fs.writeFileSync('planilha_teste.xlsx', buffer);
                console.log('Downloaded size:', buffer.length);
            });
        });
    }
});
