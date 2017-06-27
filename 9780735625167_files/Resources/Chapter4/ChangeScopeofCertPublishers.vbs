Set grp = GetObject("LDAP://CN=Cert Publishers,CN=Users,DC=west,DC=example,DC=com")
grp.Put "groupType","-2147483640"
grp.SetInfo
grp.Put "groupType","-2147483644"
grp.SetInfo
grp.SetInfogrp.add ("LDAP://CN=CA1,CN=Computers,DC=example,DC=com")
grp.SetInfogrp.add ("LDAP://CN=CA2,CN=Computers,DC=example,DC=com")
grp.SetInfo

Set grp = GetObject("LDAP://CN=Cert Publishers,CN=Users,DC=east,DC=example,DC=com")
grp.Put "groupType","-2147483640"
grp.SetInfo
grp.Put "groupType","-2147483644"
grp.SetInfo
grp.SetInfogrp.add ("LDAP://CN=CA1,CN=Computers,DC=example,DC=com")
grp.SetInfogrp.add ("LDAP://CN=CA2,CN=Computers,DC=example,DC=com")
grp.SetInfo
grp.SetInfo

