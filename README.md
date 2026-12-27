# idPowerApp

This is the code repository for [idPowerApp](https://idpowerapp.com). 

idPowerApp is a collection of applications for Microsoft Entra power users.

The initial release of this app includes the Conditional Access Documenter which allows users to generate a PowerPoint presentation out of their conditional access policies.

## Support

For issues, questions, and feature requests please use the Issues tab on this GitHub project. As this is a community project responses are on a best-effort basis.

You can also join the [idPowerApp Discord Channel](https://discord.gg/DYzBtRJS63) at [https://discord.gg/DYzBtRJS63](https://discord.gg/DYzBtRJS63)

## Contributing

This project welcomes contributions and suggestions.  

## Credits

* [Amazing Icon Downloader](https://github.com/mattl-msft/Amazing-Icon-Downloader) - An amazing tool to find the icons used in the slides.
* Icons8 - [We Can Do It](https://icons8.com/icon/1CbCOtKH87xx/we-can-do-it) icon by [Icons8](https://icons8.com)

## How it is built

* `src/reactapp` is the web app. It makes the presentation in the browser and runs on a Cloudflare Worker that only serves files. [Its README](src/reactapp/README.md) says how to run, deploy and set up sign-in.
* `src/powerpointgenerator` holds the PowerPoint template that the web app uses, and the original .NET generator.
* `src/webapi` and `src/winformapp` are the original server and desktop app. The web app no longer uses them.

The .NET code is kept to compare with [the original project](https://github.com/merill/idPowerToys). When its slides change there, port the change to `src/reactapp/src/deck`. The .NET generator uses [Syncfusion](https://www.syncfusion.com/), which needs its own licence.
