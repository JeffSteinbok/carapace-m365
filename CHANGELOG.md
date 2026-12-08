# Changelog

## 1.5.7

- Retry failed webhook deliveries up to three times and record a notification as processed once delivery attempts finish.

## 1.5.6

- Preserve non-ASCII text across HTTP chunks, save colliding attachment names separately, and protect the optional webhook mail cache with owner-only file permissions.

## 1.5.3

- Fixed Outlook search so free-text queries search message subjects and bodies, sender and subject filters work with received-time sorting, and `before` includes the entire UTC date.
- Combined searches apply sender, subject, and received-date filters to Graph's full-text hits before limiting results. Graph supplies up to 1,000 full-text hits in sent-time order.
- Outlook search now reports Microsoft Graph errors instead of returning an empty result.
