const https = require('https');

const url = "https://onedrive.live.com/:x:/g/personal/0dd5456ada276c57/IQD6b3j70yhGT4gbr65hgsj1ATOMTVDIdnDigdQgWecXNik?rtime=SjKupAK43kg&redeem=aHR0cHM6Ly8xZHJ2Lm1zL3gvYy8wZGQ1NDU2YWRhMjc2YzU3L0lRRDZiM2o3MHloR1Q0Z2JyNjVoZ3NqMUFUT01UVkRJZG5EaWdkUWdXZWNYTmlrP2U9YmRxZ1dv&download=1";

https.get(url, (res) => {
    console.log('Status:', res.statusCode);
    console.log('Content-Type:', res.headers['content-type']);
    if (res.statusCode === 302 || res.statusCode === 301) {
        console.log('Redirect location:', res.headers.location);
        let loc = res.headers.location;
        if (loc.startsWith('/')) loc = 'https://onedrive.live.com' + loc;
        https.get(loc, (res2) => {
            console.log('Redirect Status:', res2.statusCode);
            console.log('Redirect Content-Type:', res2.headers['content-type']);
        });
    }
});
