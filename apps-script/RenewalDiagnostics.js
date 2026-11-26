/** Read-only owner setup status. */
function checkRenewalSender() {
  renewalRequireBound_();
  Logger.log(JSON.stringify({runningAs:renewalEffectiveEmail_(), ownerAuthorized:renewalOwnerReady_(), sender:renewalOwnerReady_() ? RENEWAL_OWNER_EMAIL : 'Owner authorization pending'}));
}
