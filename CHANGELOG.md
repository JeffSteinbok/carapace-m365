# Changelog

## 1.7.0 (unreleased)

- Add opt-in Outlook Inbox rule tools with separate delegated read and write grants, agent and sender checks, disabled creation and signed owner approval for higher-risk changes.
- Check the complete delegated grant before saving a new token for rule access.

## 1.6.0

- Rotate credentials in private env and webhook state files with inbox checks, backups and rollback. Login now requires an output destination.

## 1.5.7

- Retry failed webhook deliveries up to three times and record a notification as processed before starting delivery.

## 1.5.6

- Preserve non-ASCII text across HTTP chunks, save colliding attachment names separately, and protect the optional webhook mail cache with owner-only file permissions.

## 1.5.3

- Fixed Outlook search so free-text queries search message subjects and bodies, sender and subject filters work with received-time sorting, and `before` includes the entire UTC date.
- Combined searches apply sender, subject, and received-date filters to Graph's full-text hits before limiting results. Graph supplies up to 1,000 full-text hits in sent-time order.
- Outlook search now reports Microsoft Graph errors instead of returning an empty result.
