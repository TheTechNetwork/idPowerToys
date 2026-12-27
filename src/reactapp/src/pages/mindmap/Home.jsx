import React from 'react';
import { makeStyles, typographyStyles } from '@fluentui/react-components';
import aadmindmap from './azureadv1.pdf'

const useStyles = makeStyles({
    text: typographyStyles.title2,
});

function Home() {
    const styles = useStyles();

    return (
        <>
            <span className={styles.text}>Microsoft Entra Mind Map</span>
            <div className="App">
                <a href={aadmindmap} target="_blank">Download Microsoft Entra Mind Map</a>
            </div>

            <iframe src={`${aadmindmap}#toolbar=0`} title="Microsoft Entra Mind Map" width='300px' height='310px'></iframe>

        </>
    );
}

export default Home;