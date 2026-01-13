import * as React from "react";
import styles from "./TopNavigation.module.scss";
import { Web } from "@pnp/sp/presets/all";
import { useEffect, useState } from "react";
import { Menubar } from "primereact/menubar";
import { MenuItem } from "primereact/menuitem";
import "./Style.css";
import { Button } from "primereact/button";
import { Dropdown } from "primereact/Dropdown";

interface IProps {
  context: any;
}
interface IMenuItem {
  label: string;
  url: string;
  comparedString: string;
  className?: string;
  items?: any[];
  isActive: boolean;
}

// global variables
const sp: any = Web("https://yasholding.sharepoint.com/sites/GroupnetUAT");
// const sp: any = Web("https://chandrudemo.sharepoint.com/sites/YASIntranetNew");

const logo: any = require("./YASlogo.png");

const TopNavigation = (props: IProps) => {
  let absoluteUrl: string = props.context.pageContext.web.absoluteUrl;
  const curUserEmail: string = props.context.pageContext.user.email;
  const _defaultUsers: string[] = [
    "ambarish.haridathan@yasholding.ae",
    "raid.bushara@yasholding.ae",
    "craig.brunjes@yasholding.ae",
    // "spo.dev@yasholding.ae",
  ];

  // state variables
  const [navItems, setnavItems] = useState<MenuItem[]>([]);
  const [btnText, setbtnText] = useState<string>("");

  // functions
  const getRepresentative = async (): Promise<boolean> => {
    try {
      const res: any[] = await sp.lists
        .getByTitle("BotRepresentativeConfigList")
        .items.select("Representative/EMail", "Representative/Title")
        .expand("Representative")
        .filter(`Representative/EMail eq '${curUserEmail}'`)
        .get();

      const isRepresentative = res.length > 0;
      return isRepresentative;
    } catch (err) {
      errFunction(err, "getRepresentative");
      return false;
    }
  };

  const getNavigation = (): void => {
    sp.lists
      .getByTitle("NavigationConfig")
      .items.select("*,ParentLink/Title")
      .expand("ParentLink")
      .get()
      .then(async (res: any) => {
        let _navArr: IMenuItem[] = [];
        const parents: any[] = res.filter(
          (_item: any) => _item.LinkType == "Parent"
        );

        const _adminFlag = await getRepresentative();

        for (const nav of parents) {
          let _curNavs: any[] = res.filter(
            (links: any) =>
              links.LinkType == "Child" && nav.Id == links.ParentLinkId
          );

          let navItem: IMenuItem = {
            label: nav.Title,
            url: nav.Url,
            className:
              window.location.href.toLowerCase() == nav.Url?.toLowerCase() &&
              styles.activeLink,
            comparedString: nav.ComparedString,
            isActive: false,
          };

          if (_curNavs.length > 0) {
            // if (!_adminFlag && nav.Title == "Systems") {
            //   _curNavs = _curNavs.filter(
            //     (c: any) => c.Title != "Bot Unanswered"
            //   );
            // }
            if (!_defaultUsers.includes(curUserEmail)) {
              _curNavs = _curNavs.filter(
                (c: any) => c.Title != "Bot Unanswered"
              );
            }

            navItem.items = _curNavs.map(
              (child): IMenuItem => ({
                label: child.Title,
                url: child.Url,
                comparedString: child.ComparedString,
                isActive: false,
              })
            );
          }
          if (navItem.items) {
            navItem.items = navItem.items.sort((a, b) =>
              a.label.localeCompare(b.label)
            );
          }
          _navArr.push(navItem);
        }

        let _homeIndex: number = _navArr.findIndex(
          (nav: IMenuItem) => nav.label == "Home"
        );
        let _imsIndex: number = _navArr.findIndex(
          (nav: IMenuItem) => nav.label == "IMS Library"
        );

        if (_imsIndex != -1) {
          _navArr[_imsIndex].isActive = window.location.href
            .toLowerCase()
            .includes(_navArr[_imsIndex].comparedString?.toLowerCase());
        }
        if (_homeIndex != -1 && !_navArr[_imsIndex].isActive) {
          // _navArr[_homeIndex].isActive = window.location.href
          //   .toLowerCase()
          //   .includes(_navArr[_homeIndex].comparedString?.toLowerCase());

          // for prod
          _navArr[_homeIndex].isActive =
            window.location.pathname.toLowerCase() ==
            _navArr[_homeIndex].comparedString?.toLowerCase();
        }

        if (!_navArr[_imsIndex].isActive && !_navArr[_homeIndex].isActive) {
          _navArr = _navArr.map((n) => {
            let _flag: boolean = false;

            // _flag = window.location.href
            //   .toLowerCase()
            //   .includes(n.comparedString?.toLowerCase());

            // for prod
            _flag =
              window.location.pathname.toLowerCase() ==
              n.comparedString?.toLowerCase();

            return {
              ...n,
              isActive: _flag,
            };
          });
        }

        btnFunction(_navArr);
      })
      .catch((err) => errFunction(err, "getNavigation"));
  };

  const btnFunction = (_navArr: MenuItem[]): void => {
    let _buttonText: string = "";

    if (
      props.context.pageContext.web.title.toLowerCase() ==
        "Groupnet UAT".toLowerCase() &&
      props.context.pageContext.site.serverRequestPath.toLowerCase() ==
        "/sites/GroupnetUAT/SitePages/Home.aspx".toLowerCase()
    ) {
      _buttonText = "My Workspace";
    }
    if (
      props.context.pageContext.web.title.toLowerCase() ==
      "Groupnet HR".toLowerCase()
      // "YASHR".toLowerCase()
    ) {
      _buttonText = "HR Admin";
    } else {
      _buttonText = "My Workspace";
    }
    setbtnText(_buttonText);
    setnavItems([..._navArr]);
  };

  const handleClick = () => {
    if (btnText === "My Workspace") {
      // window.open(`${absoluteUrl}/SitePages/Myworkspace.aspx`, "_self");
      window.open(
        `https://yasholding.sharepoint.com/sites/groupnet/SitePages/Myworkspace.aspx`,
        // `https://chandrudemo.sharepoint.com/sites/YASIntranetNew/SitePages/Myworkspace.aspx`,

        "_self"
      );
    } else {
      window.open(
        `https://yasholding.sharepoint.com/sites/groupnetHR/SitePages/HRAdmin.aspx`,
        // `https://chandrudemo.sharepoint.com/sites/YASHR/SitePages/HRAdmin.aspx`,
        "_self"
      );
    }
  };

  const DrpDownOnclick = (link: string) => {
    window.open(link, "_self");
  };

  const init = (): void => {
    getNavigation();
  };

  useEffect(() => {
    init();
  }, []);

  // err function
  const errFunction = (err: string, funcName: string): void => {
    console.log(err, funcName);
  };

  return (
    <div className={`${styles.customMenubar} customMenubar`}>
      <div className={styles.navItems}>
        {navItems.map((_links: IMenuItem) => {
          let activeStatus: boolean = false;

          if (_links.label == "IMS Library") {
            activeStatus = window.location.href
              .toLowerCase()
              .endsWith(_links.comparedString?.toLowerCase());
          }

          if (!activeStatus) {
            // activeStatus = window.location.href
            //   .toLowerCase()
            //   .includes(_links.comparedString?.toLowerCase());

            // for prod
            activeStatus =
              window.location.pathname.toLowerCase() ==
              _links.comparedString?.toLowerCase();
          }

          activeStatus = _links.isActive || false;

          if (_links.items) {
            return (
              <div>
                <Dropdown
                  className={
                    _links.items.some(
                      (_n: IMenuItem) =>
                        // window.location.href
                        //   .toLowerCase()
                        //   .includes(_n.comparedString?.toLowerCase())

                        // for prod
                        window.location.pathname.toLowerCase() ==
                        _n.comparedString?.toLowerCase()
                    )
                      ? "activeTab"
                      : "inactiveTab"
                  }
                  options={_links.items}
                  placeholder={_links.label}
                  value={_links.label}
                  onChange={(e) => {
                    DrpDownOnclick(e.value.url);
                  }}
                />
              </div>
            );
          } else {
            return (
              <a
                className={activeStatus ? "activeTab" : "inactiveTab"}
                onClick={() => {
                  window.open(_links.url, "_self");
                }}
              >
                {_links.label}
              </a>
            );
          }
        })}
      </div>

      <div className={styles.logo}>
        {btnText && (
          <Button id="header-btn" onClick={handleClick}>
            {btnText}
          </Button>
        )}
        <img src={logo} alt="wait" />
      </div>
    </div>
  );
};

export default TopNavigation;
