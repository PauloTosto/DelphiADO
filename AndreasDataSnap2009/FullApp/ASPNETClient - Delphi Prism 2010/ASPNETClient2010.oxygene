<Project DefaultTargets="Build" xmlns="http://schemas.microsoft.com/developer/msbuild/2003" ToolsVersion="3.5">
  <PropertyGroup>
    <ProjectTypeGuids>{349c5851-65df-11da-9384-00065b846f21};{656346D9-4656-40DA-A068-22D5425D4639}</ProjectTypeGuids>
    <OutputType>Library</OutputType>
    <RootNamespace>ASPNETClient2010</RootNamespace>
    <AssemblyName>ASPNETClient2010</AssemblyName>
    <Configuration Condition="'$(Configuration)' == ''">Release</Configuration>
    <TargetFrameworkVersion>v3.5</TargetFrameworkVersion>
    <ProjectGuid>{9AF334BA-BB65-4E47-801E-D92CE606E15D}</ProjectGuid>
    <RunPostBuildEvent>OnBuildSuccess</RunPostBuildEvent>
  </PropertyGroup>
  <PropertyGroup Condition=" '$(Configuration)' == 'Debug' ">
    <DefineConstants>DEBUG;TRACE;</DefineConstants>
    <OutputPath>./bin</OutputPath>
    <GeneratePDB>True</GeneratePDB>
    <GenerateMDB>True</GenerateMDB>
  </PropertyGroup>
  <PropertyGroup Condition=" '$(Configuration)' == 'Release' ">
    <OutputPath>./bin</OutputPath>
    <EnableAsserts>False</EnableAsserts>
  </PropertyGroup>
  <ItemGroup>
    <Reference Include="Borland.Data.AdoDBXClient">
      <HintPath>..\..\..\..\..\..\..\..\Program Files %28x86%29\Common Files\CodeGear Shared\Delphi Prism\Shared Assemblies\7.0\Borland.Data.AdoDBXClient.dll</HintPath>
      <Name>Borland.Data.AdoDBXClient.dll</Name>
      <Private>True</Private>
    </Reference>
    <Reference Include="Borland.Data.DbxCommonDriver">
      <HintPath>$(ProgramFiles)\Common Files\CodeGear Shared\Delphi Prism\Shared Assemblies\7.0\Borland.Data.DbxCommonDriver.dll</HintPath>
      <Name>Borland.Data.DbxCommonDriver.dll</Name>
      <Private>True</Private>
    </Reference>
    <Reference Include="Borland.Delphi">
      <HintPath>$(ProgramFiles)\Common Files\CodeGear Shared\Delphi Prism\Shared Assemblies\7.0\Borland.Delphi.dll</HintPath>
      <Name>Borland.Delphi.dll</Name>
      <Private>True</Private>
    </Reference>
    <Reference Include="Borland.VclDbRtl">
      <HintPath>$(ProgramFiles)\Common Files\CodeGear Shared\Delphi Prism\Shared Assemblies\7.0\Borland.VclDbRtl.dll</HintPath>
      <Name>Borland.VclDbRtl.dll</Name>
      <Private>True</Private>
    </Reference>
    <Reference Include="Borland.VclRtl">
      <HintPath>$(ProgramFiles)\Common Files\CodeGear Shared\Delphi Prism\Shared Assemblies\7.0\Borland.VclRtl.dll</HintPath>
      <Name>Borland.VclRtl.dll</Name>
      <Private>True</Private>
    </Reference>
    <Reference Include="mscorlib">
      <HintPath>mscorlib.dll</HintPath>
    </Reference>
    <Reference Include="System" />
    <Reference Include="System.Configuration" />
    <Reference Include="System.Core">
      <HintPath>$(ProgramFiles)\Reference Assemblies\Microsoft\Framework\v3.5\System.Core.dll</HintPath>
    </Reference>
    <Reference Include="System.Data" />
    <Reference Include="System.Data.DataSetExtensions">
      <HintPath>$(ProgramFiles)\Reference Assemblies\Microsoft\Framework\v3.5\System.Data.DataSetExtensions.dll</HintPath>
    </Reference>
    <Reference Include="System.Drawing" />
    <Reference Include="System.EnterpriseServices" />
    <Reference Include="System.Web" />
    <Reference Include="System.Web.Mobile" />
    <Reference Include="System.Web.Services" />
    <Reference Include="System.Xml" />
    <Reference Include="System.Xml.Linq">
      <HintPath>$(ProgramFiles)\Reference Assemblies\Microsoft\Framework\v3.5\System.Xml.Linq.dll</HintPath>
    </Reference>
  </ItemGroup>
  <ItemGroup>
    <Content Include="Global.asax" />
    <Compile Include="Global.asax.pas">
      <DependentUpon>Global.asax</DependentUpon>
    </Compile>
    <Content Include="MainForm.aspx" />
    <Compile Include="MainForm.aspx.designer.pas">
      <Subtype>ASPXCodeBehind</Subtype>
      <DesignableClassName>ASPNETClient2010.MainForm</DesignableClassName>
    </Compile>
    <Compile Include="MainForm.aspx.pas">
      <Subtype>ASPXCodeBehind</Subtype>
      <DesignableClassName>ASPNETClient2010.MainForm</DesignableClassName>
    </Compile>
    <Content Include="Web.config" />
  </ItemGroup>
  <ItemGroup>
    <Folder Include="Properties\" />
  </ItemGroup>
  <ProjectExtensions>
    <VisualStudio>
      <FlavorProperties Guid="{349c5851-65df-11da-9384-00065b846f21}">
        <WebProjectProperties>
          <UseIIS>False</UseIIS>
          <AutoAssignPort>True</AutoAssignPort>
          <DevelopmentServerPort>51590</DevelopmentServerPort>
          <DevelopmentServerVPath>/</DevelopmentServerVPath>
          <IISUrl>
          </IISUrl>
          <NTLMAuthentication>False</NTLMAuthentication>
          <UseCustomServer>False</UseCustomServer>
          <CustomServerUrl>
          </CustomServerUrl>
          <SaveServerSettingsInUserFile>False</SaveServerSettingsInUserFile>
        </WebProjectProperties>
      </FlavorProperties>
      <FlavorProperties Guid="{349c5851-65df-11da-9384-00065b846f21}" User="">
        <WebProjectProperties>
          <StartPageUrl>
          </StartPageUrl>
          <StartAction>CurrentPage</StartAction>
          <AspNetDebugging>True</AspNetDebugging>
          <NativeDebugging>False</NativeDebugging>
          <SQLDebugging>False</SQLDebugging>
          <PublishCopyOption>RunFiles</PublishCopyOption>
          <PublishTargetLocation>
          </PublishTargetLocation>
          <PublishDeleteAllFiles>False</PublishDeleteAllFiles>
          <PublishCopyAppData>True</PublishCopyAppData>
          <ExternalProgram>
          </ExternalProgram>
          <StartExternalURL>
          </StartExternalURL>
          <StartCmdLineArguments>
          </StartCmdLineArguments>
          <StartWorkingDirectory>
          </StartWorkingDirectory>
          <EnableENC>False</EnableENC>
          <AlwaysStartWebServerOnDebug>True</AlwaysStartWebServerOnDebug>
          <EnableWcfTestClientForSVC>False</EnableWcfTestClientForSVC>
        </WebProjectProperties>
      </FlavorProperties>
    </VisualStudio>
  </ProjectExtensions>
  <Import Project="$(MSBuildExtensionsPath)\RemObjects Software\Oxygene\RemObjects.Oxygene.targets" />
  <Import Project="$(MSBuildExtensionsPath)\Microsoft\VisualStudio\v9.0\WebApplications\Microsoft.WebApplication.targets" />
</Project>