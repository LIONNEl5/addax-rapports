// Réglages publics (config.json) + réglages privés (secret GitHub ADAR_PRIVATE :
// destinataires, objet du fil, signature). Rien de privé n'est dans le dépôt.
'use strict';
const base = require('../config.json');

let priv = {};
if (process.env.ADAR_PRIVATE) {
  try { priv = JSON.parse(process.env.ADAR_PRIVATE); }
  catch (e) { throw new Error('Le secret ADAR_PRIVATE n\'est pas un JSON valide : ' + e.message); }
}
const config = Object.assign({}, base, priv);
config.require = () => {
  const missing = ['to', 'addax_thread_subject', 'greeting_name', 'signature'].filter(k => !config[k]);
  if (missing.length) throw new Error('Réglages manquants dans le secret ADAR_PRIVATE : ' + missing.join(', '));
};
module.exports = config;
