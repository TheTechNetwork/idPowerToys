import { makeStyles, tokens, Button } from "@fluentui/react-components";
import * as React from "react";
import { CalendarMonthRegular, } from "@fluentui/react-icons";
import { useMsal } from "@azure/msal-react";
import { useState } from 'react';
import { MessageBar, MessageBarActions, MessageBarBody, Spinner } from "@fluentui/react-components";
import { apiConfig } from "../authConfig"
import { getAccessToken } from "../auth"

const useStyles = makeStyles({
    wrapper: {
        marginTop: tokens.spacingVerticalM,
        columnGap: "15px",
        display: "flex",
    },
});

export const CaDocGenButton = ({ isManual, caPolicyJson, maskOptions, groupSlidesByState}) => {
    const styles = useStyles();
    const { instance } = useMsal();
    const [showProgress, setShowProgress] = useState(false);
    const [showErrorAlert, setShowErrorAlert] = useState(false);

    const dismissAlert = async (e) => {
        setShowErrorAlert(false);
    }

    const handleClick = async () => {
        setShowProgress(true);
        setShowErrorAlert(false);

        if (maskOptions == null) { maskOptions = [""] }
        if (groupSlidesByState == null) { groupSlidesByState = true; }

        if (maskOptions == null) { maskOptions = [""] }
        let policy = {
            conditionalAccessPolicyJson: caPolicyJson,
            isManual: isManual,
            isMaskPolicy: maskOptions.includes("Policy name"),
            isMaskGroup: maskOptions.includes("Group"),
            isMaskUser: maskOptions.includes("User"),
            isMaskApplication: maskOptions.includes("Application"),
            isMaskTenant: maskOptions.includes("External tenant"),
            isMaskTermsOfUse: maskOptions.includes("Terms of use"),
            isMaskNamedLocation: maskOptions.includes("Named location"),
            groupSlidesByState: groupSlidesByState
        };

        let token;
        try {
            token = await getAccessToken(instance);
        } catch {
            setShowErrorAlert(true);
            setShowProgress(false);
            return;
        }
        // Undefined means the browser is on its way to the sign-in page.
        if (token === undefined) { return; }

        const options = {
            method: 'POST',
            headers: {
                'Content-type': 'application/json',
                'X-PowerPointGeneration-Token': token
            },
            body: JSON.stringify(policy)
        };


        fetch(apiConfig.powerPointEndPoint + '/powerpoint', options)
            .then((response) => {
                if (response.ok) {
                    return response.blob();
                }
                return null;
            })
            .then((blob) => {
                if (blob === null) {
                    setShowErrorAlert(true);
                }
                else {
                    // 2. Create blob link to download
                    const url = window.URL.createObjectURL(new Blob([blob]));
                    const link = document.createElement('a');
                    link.href = url;
                    link.setAttribute('download', `Conditional Access Policy Documentation.pptx`);
                    // 3. Append to html page
                    document.body.appendChild(link);
                    // 4. Force download
                    link.click();
                    // 5. Clean up and remove the link
                    link.parentNode.removeChild(link);
                }
                setShowProgress(false);
            })
            .catch((error) => {
                setShowErrorAlert(true);
                setShowProgress(false);
            });
    };

    return (
        <>
            <div className={styles.wrapper}>
                <Button appearance="primary" icon={<CalendarMonthRegular />}
                    onClick={handleClick}
                >
                    Generate documentation
                </Button> {showProgress && <Spinner label="Creating presentation..." size="small" />}
            </div>
            {showErrorAlert &&
                <div style={{ display: "flex", flexDirection: "column", gap: "10px", marginTop: "20px" }}>
                    <MessageBar intent="error">
                        <MessageBarBody>Sorry something went wrong. Please try again.</MessageBarBody>
                        <MessageBarActions>
                            <Button appearance="transparent" onClick={dismissAlert}>Dismiss</Button>
                        </MessageBarActions>
                    </MessageBar>
                </div>
            }
        </>
    );
};