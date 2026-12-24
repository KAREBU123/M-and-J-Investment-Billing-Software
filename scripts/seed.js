'use strict';
// WARNING: wipes ALL data.  `npm run seed` = clean start (one admin user);  `npm run seed:demo` = sample data.
const biz = require('../backend/business');
if (process.argv[2] === 'demo') { biz.setup(); console.log('Demo data created. Login: admin@demo.com / admin123'); }
else { biz.setupClean(); console.log('Clean database created. Login: admin@demo.com / admin'); }
